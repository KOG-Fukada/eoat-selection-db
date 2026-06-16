#!/usr/bin/env python3
"""source配下のExcelブック構造を調査し、Excel/Markdownレポートを出力する。"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    from openpyxl import Workbook, load_workbook
except ModuleNotFoundError:
    Workbook = None
    load_workbook = None

ROOT_DIR = Path(__file__).resolve().parents[1]
SOURCE_DIR = ROOT_DIR / "source"
OUTPUT_DIR = ROOT_DIR / "output"
REPORT_XLSX = OUTPUT_DIR / "source_profile_report.xlsx"
REPORT_MD = OUTPUT_DIR / "source_profile_report.md"
EXCEL_SUFFIXES = {".xlsx", ".xlsm"}
KEYWORDS = ("id", "ID", "コード", "型式", "品番", "製品名", "メーカー名", "名称", "番号", "No", "Ｎｏ")
HIGH_BLANK_RATE = 0.5
DUPLICATE_RATE = 0.5


@dataclass
class ColumnProfile:
    name: str
    index: int
    blank_count: int
    blank_rate: float
    unique_count: int
    duplicate_count: int
    duplicate_rate: float
    is_key_candidate: bool
    is_duplicate_attention: bool


@dataclass
class SheetProfile:
    file_path: Path
    file_name: str
    sheet_name: str
    max_row: int
    max_column: int
    data_row_count: int
    header_row: int | None
    column_names: list[str]
    blank_row_count: int
    blank_column_count: int
    columns: list[ColumnProfile]
    error: str = ""


def is_target_workbook(path: Path) -> bool:
    """調査対象のExcelファイルか判定する。"""
    if path.name.startswith("~$"):
        return False
    return path.suffix.lower() in EXCEL_SUFFIXES


def discover_workbooks() -> list[Path]:
    """source配下から調査対象Excelファイルを再帰的に探す。"""
    if not SOURCE_DIR.exists():
        return []
    return sorted(path for path in SOURCE_DIR.rglob("*") if path.is_file() and is_target_workbook(path))


def is_blank(value: Any) -> bool:
    """Excelセル値を空欄として扱うか判定する。"""
    return value is None or (isinstance(value, str) and value.strip() == "")


def normalize_header(value: Any, index: int) -> str:
    """列名を日本語のまま文字列化する。空欄列には仮の列名を付ける。"""
    if is_blank(value):
        return f"未命名列_{index}"
    return str(value).strip()


def find_header_row(rows: list[tuple[Any, ...]]) -> int | None:
    """先頭付近から最も見出しらしい行を推定する。"""
    best_row = None
    best_score = 0
    for row_number, row in enumerate(rows[:20], start=1):
        non_blank = sum(not is_blank(value) for value in row)
        text_like = sum(isinstance(value, str) and value.strip() for value in row)
        score = non_blank + text_like
        if non_blank > 0 and score > best_score:
            best_row = row_number
            best_score = score
    return best_row


def profile_sheet(file_path: Path, sheet: Any) -> SheetProfile:
    """1シートの構造を調査する。"""
    rows = list(sheet.iter_rows(values_only=True))
    max_row = sheet.max_row or 0
    max_column = sheet.max_column or 0
    blank_row_count = sum(all(is_blank(value) for value in row) for row in rows)

    header_row = find_header_row(rows)
    if header_row is None:
        return SheetProfile(
            file_path=file_path,
            file_name=file_path.name,
            sheet_name=sheet.title,
            max_row=max_row,
            max_column=max_column,
            data_row_count=0,
            header_row=None,
            column_names=[],
            blank_row_count=blank_row_count,
            blank_column_count=max_column,
            columns=[],
        )

    header_values = rows[header_row - 1] if header_row <= len(rows) else tuple()
    column_names = [normalize_header(value, index) for index, value in enumerate(header_values, start=1)]
    if len(column_names) < max_column:
        column_names.extend(f"未命名列_{index}" for index in range(len(column_names) + 1, max_column + 1))

    data_rows = rows[header_row:]
    non_empty_data_rows = [row for row in data_rows if not all(is_blank(value) for value in row)]
    data_row_count = len(non_empty_data_rows)

    columns: list[ColumnProfile] = []
    blank_column_count = 0
    for col_index in range(1, max_column + 1):
        values = [row[col_index - 1] if col_index - 1 < len(row) else None for row in non_empty_data_rows]
        blank_count = sum(is_blank(value) for value in values)
        non_blank_values = [str(value).strip() for value in values if not is_blank(value)]
        unique_count = len(set(non_blank_values))
        duplicate_count = len(non_blank_values) - unique_count
        blank_rate = blank_count / data_row_count if data_row_count else 0.0
        duplicate_rate = duplicate_count / len(non_blank_values) if non_blank_values else 0.0
        if data_row_count and blank_count == data_row_count:
            blank_column_count += 1
        name = column_names[col_index - 1] if col_index - 1 < len(column_names) else f"未命名列_{col_index}"
        has_key_word = any(keyword in name for keyword in KEYWORDS)
        uniqueness_rate = unique_count / len(non_blank_values) if non_blank_values else 0.0
        is_key_candidate = bool(non_blank_values) and blank_rate <= 0.1 and (uniqueness_rate >= 0.8 or has_key_word)
        is_duplicate_attention = bool(non_blank_values) and duplicate_rate >= DUPLICATE_RATE and unique_count <= max(20, len(non_blank_values) * 0.5)
        columns.append(
            ColumnProfile(
                name=name,
                index=col_index,
                blank_count=blank_count,
                blank_rate=blank_rate,
                unique_count=unique_count,
                duplicate_count=duplicate_count,
                duplicate_rate=duplicate_rate,
                is_key_candidate=is_key_candidate,
                is_duplicate_attention=is_duplicate_attention,
            )
        )

    return SheetProfile(
        file_path=file_path,
        file_name=file_path.name,
        sheet_name=sheet.title,
        max_row=max_row,
        max_column=max_column,
        data_row_count=data_row_count,
        header_row=header_row,
        column_names=column_names,
        blank_row_count=blank_row_count,
        blank_column_count=blank_column_count,
        columns=columns,
    )


def profile_workbooks(workbooks: list[Path]) -> list[SheetProfile]:
    """複数ブックを読み取り、シート単位の調査結果を返す。"""
    profiles: list[SheetProfile] = []
    if load_workbook is None:
        for file_path in workbooks:
            profiles.append(
                SheetProfile(
                    file_path=file_path,
                    file_name=file_path.name,
                    sheet_name="(読取不可)",
                    max_row=0,
                    max_column=0,
                    data_row_count=0,
                    header_row=None,
                    column_names=[],
                    blank_row_count=0,
                    blank_column_count=0,
                    columns=[],
                    error="openpyxlがインストールされていないため読取できません。",
                )
            )
        return profiles
    for file_path in workbooks:
        try:
            workbook = load_workbook(file_path, read_only=True, data_only=True, keep_vba=file_path.suffix.lower() == ".xlsm")
            for sheet in workbook.worksheets:
                profiles.append(profile_sheet(file_path, sheet))
            workbook.close()
        except Exception as exc:  # noqa: BLE001 - 調査継続のためファイル単位で例外を記録する
            profiles.append(
                SheetProfile(
                    file_path=file_path,
                    file_name=file_path.name,
                    sheet_name="(読取エラー)",
                    max_row=0,
                    max_column=0,
                    data_row_count=0,
                    header_row=None,
                    column_names=[],
                    blank_row_count=0,
                    blank_column_count=0,
                    columns=[],
                    error=f"{type(exc).__name__}: {exc}",
                )
            )
    return profiles


def relative(path: Path) -> str:
    """リポジトリルートからの相対パス文字列を返す。"""
    try:
        return path.relative_to(ROOT_DIR).as_posix()
    except ValueError:
        return path.as_posix()



def xml_escape(value: Any) -> str:
    """XLSX XML用に値をエスケープする。"""
    text = "" if value is None else str(value)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def column_letter(index: int) -> str:
    """1始まりの列番号をExcel列記号に変換する。"""
    result = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def sheet_xml(rows: list[list[Any]]) -> str:
    """最小限のワークシートXMLを生成する。"""
    row_xml = []
    for row_index, row in enumerate(rows, start=1):
        cells = []
        for col_index, value in enumerate(row, start=1):
            ref = f"{column_letter(col_index)}{row_index}"
            cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{xml_escape(value)}</t></is></c>')
        row_xml.append(f'<row r="{row_index}">{"".join(cells)}</row>')
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + "".join(row_xml) + '</sheetData></worksheet>'


def write_minimal_xlsx_report(workbooks: list[Path], profiles: list[SheetProfile]) -> None:
    """openpyxl未導入環境向けに、標準ライブラリだけで最小限のXLSXを出力する。"""
    import zipfile

    sheets = [
        ("調査概要", [
            ["項目", "値"],
            ["調査日時", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ["調査対象ファイル数", len(workbooks)],
            ["調査対象シート数", len(profiles)],
            ["注意", "openpyxl未導入のため、Excel読取が必要な詳細調査は未実施です。"],
        ]),
        ("対象ファイル一覧", [["ファイルパス", "ファイル名"], *[[relative(path), path.name] for path in workbooks]]),
        ("シート概要", [["ファイルパス", "ファイル名", "シート名", "読取エラー"], *[[relative(p.file_path), p.file_name, p.sheet_name, p.error] for p in profiles]]),
    ]
    workbook_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
    workbook_xml += "".join(f'<sheet name="{xml_escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>' for idx, (name, _rows) in enumerate(sheets, start=1))
    workbook_xml += '</sheets></workbook>'
    rels_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    rels_xml += '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    wb_rels_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    wb_rels_xml += "".join(f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>' for idx in range(1, len(sheets) + 1))
    wb_rels_xml += '</Relationships>'
    content_types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    content_types += "".join(f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for idx in range(1, len(sheets) + 1))
    content_types += '</Types>'
    with zipfile.ZipFile(REPORT_XLSX, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", rels_xml)
        archive.writestr("xl/workbook.xml", workbook_xml)
        archive.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        for idx, (_name, rows) in enumerate(sheets, start=1):
            archive.writestr(f"xl/worksheets/sheet{idx}.xml", sheet_xml(rows))

def write_excel_report(workbooks: list[Path], profiles: list[SheetProfile]) -> None:
    """Excel形式の調査レポートを出力する。"""
    if Workbook is None:
        write_minimal_xlsx_report(workbooks, profiles)
        return
    wb = Workbook()
    summary = wb.active
    summary.title = "調査概要"
    summary.append(["項目", "値"])
    summary.append(["調査日時", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    summary.append(["調査対象ファイル数", len(workbooks)])
    summary.append(["調査対象シート数", len(profiles)])
    summary.append(["出力ファイル", relative(REPORT_XLSX)])

    files_ws = wb.create_sheet("対象ファイル一覧")
    files_ws.append(["ファイルパス", "ファイル名"])
    for path in workbooks:
        files_ws.append([relative(path), path.name])

    sheets_ws = wb.create_sheet("シート概要")
    sheets_ws.append(["ファイルパス", "ファイル名", "シート名", "最大行数", "最大列数", "データ行数", "見出し行", "完全空白行数", "完全空白列数", "列名一覧", "読取エラー"])
    for profile in profiles:
        sheets_ws.append([
            relative(profile.file_path), profile.file_name, profile.sheet_name, profile.max_row, profile.max_column,
            profile.data_row_count, profile.header_row, profile.blank_row_count, profile.blank_column_count,
            ", ".join(profile.column_names), profile.error,
        ])

    columns_ws = wb.create_sheet("列プロファイル")
    columns_ws.append(["ファイルパス", "シート名", "列番号", "列名", "空欄数", "空欄率", "ユニーク値数", "重複数", "重複率", "キー候補", "重複注意"])
    for profile in profiles:
        for column in profile.columns:
            columns_ws.append([
                relative(profile.file_path), profile.sheet_name, column.index, column.name, column.blank_count,
                round(column.blank_rate, 4), column.unique_count, column.duplicate_count, round(column.duplicate_rate, 4),
                "候補" if column.is_key_candidate else "", "注意" if column.is_duplicate_attention else "",
            ])

    wb.save(REPORT_XLSX)


def write_markdown_report(workbooks: list[Path], profiles: list[SheetProfile]) -> None:
    """Markdown形式の調査レポートを出力する。"""
    lines: list[str] = []
    lines.append("# source Excel構造調査レポート")
    lines.append("")
    lines.append(f"- 調査日時: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"- 調査対象ファイル数: {len(workbooks)}")
    lines.append(f"- 調査対象シート数: {len(profiles)}")
    lines.append("")

    lines.append("## 調査対象ファイル一覧")
    if workbooks:
        for path in workbooks:
            lines.append(f"- `{relative(path)}`")
    else:
        lines.append("- 調査対象のExcelファイルは見つかりませんでした。`source/` 配下に `.xlsx` または `.xlsm` を配置してください。")
    lines.append("")

    lines.append("## 各ファイルのシート一覧・列名一覧")
    by_file: dict[Path, list[SheetProfile]] = {}
    for profile in profiles:
        by_file.setdefault(profile.file_path, []).append(profile)
    for file_path, file_profiles in by_file.items():
        lines.append(f"### `{relative(file_path)}`")
        for profile in file_profiles:
            lines.append(f"- シート: `{profile.sheet_name}` / 最大行数: {profile.max_row} / 最大列数: {profile.max_column} / データ行数: {profile.data_row_count}")
            if profile.error:
                lines.append(f"  - 読取エラー: {profile.error}")
            elif profile.column_names:
                lines.append(f"  - 列名一覧: {', '.join(profile.column_names)}")
            else:
                lines.append("  - 列名一覧: 取得できませんでした。")
        lines.append("")

    lines.append("## 空欄率が高い列")
    high_blank_columns = [(p, c) for p in profiles for c in p.columns if c.blank_rate >= HIGH_BLANK_RATE]
    if high_blank_columns:
        for profile, column in high_blank_columns:
            lines.append(f"- `{relative(profile.file_path)}` / `{profile.sheet_name}` / `{column.name}`: 空欄率 {column.blank_rate:.1%}")
    else:
        lines.append("- 空欄率50%以上の列は検出されませんでした。")
    lines.append("")

    lines.append("## キー候補列")
    key_candidates = [(p, c) for p in profiles for c in p.columns if c.is_key_candidate]
    if key_candidates:
        for profile, column in key_candidates:
            lines.append(f"- `{relative(profile.file_path)}` / `{profile.sheet_name}` / `{column.name}`: 空欄率 {column.blank_rate:.1%}, ユニーク値数 {column.unique_count}")
    else:
        lines.append("- キー候補列は検出されませんでした。候補は確定ではなく、データ内容の確認が必要です。")
    lines.append("")

    lines.append("## 重複注意列")
    duplicate_columns = [(p, c) for p in profiles for c in p.columns if c.is_duplicate_attention]
    if duplicate_columns:
        for profile, column in duplicate_columns:
            lines.append(f"- `{relative(profile.file_path)}` / `{profile.sheet_name}` / `{column.name}`: 重複率 {column.duplicate_rate:.1%}, ユニーク値数 {column.unique_count}")
    else:
        lines.append("- 重複注意列は検出されませんでした。")
    lines.append("")

    lines.append("## 統合前に確認すべき事項")
    lines.extend([
        "- 見出し行の推定が正しいか、人手で確認してください。",
        "- キー候補列は確定キーではありません。ID、型式、品番、製品名、メーカー名などの組み合わせを確認してください。",
        "- 同名列でもDBごとに意味が異なる可能性があります。業務用語を勝手に統一せず、定義を確認してください。",
        "- 空欄率が高い列は、未入力なのか、対象外なのか、別シート参照なのかを確認してください。",
        "- 重複が多い列は、分類列として使うのか、キーとして不適切なのかを確認してください。",
    ])
    lines.append("")

    lines.append("## Codexまたは人間が次に行うべき推奨作業")
    lines.extend([
        "- 6つの個別DBそれぞれについて、主キー候補と参照元情報の持ち方を決める。",
        "- `schema/workbook_schema.yaml` の列定義と実ファイル列名の差分を確認する。",
        "- `schema/master_values.yaml` の分類値に不足がないか確認する。",
        "- 次回以降、source mappingとデータ品質チェック方針を作成する。",
        "- 業務判断が必要な対応可否・推奨理由・制約条件は、人間レビューを前提にする。",
    ])
    lines.append("")

    REPORT_MD.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    """エントリーポイント。"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    workbooks = discover_workbooks()
    if not workbooks:
        print("調査対象のExcelファイルは見つかりませんでした。source/配下に.xlsxまたは.xlsmを配置してください。")
    else:
        print("調査対象ファイル:")
        for path in workbooks:
            print(f"- {relative(path)}")

    profiles = profile_workbooks(workbooks)
    write_excel_report(workbooks, profiles)
    write_markdown_report(workbooks, profiles)
    print(f"Excelレポートを出力しました: {relative(REPORT_XLSX)}")
    print(f"Markdownレポートを出力しました: {relative(REPORT_MD)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
