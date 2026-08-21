# -*- coding: utf-8 -*-
"""将 Power BI 下载的 Vendor Rating 文件合并为系统导入 Excel。

输出规则：
- 固定覆盖 92 个供应商 × 3 个地区 × 2 类报表 = 552 个来源文件。
- 源文件有多条评分时逐条输出，保留数值和月份，不合并成文本。
- 源文件不存在或没有数据时，数据字段填写 N/A。
- 同名文件存在 (2)/(3) 时，优先读取不带序号的原始文件。
- 输出包含 Import_Data（导入数据）和 Audit（文件核对）两个工作表。

运行：
    python merge_vendor_rating_for_import.py

指定目录或输出文件：
    python merge_vendor_rating_for_import.py \
        --input "D:\\Users\\lenovo\\Downloads" \
        --output "D:\\Users\\lenovo\\Downloads\\Vendor_Rating_System_Import.xlsx"
"""

from __future__ import annotations

import argparse
import re
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


DEFAULT_INPUT_DIR = Path(r"D:\Users\lenovo\Downloads")
DEFAULT_OUTPUT_NAME = "Vendor_Rating_System_Import.xlsx"
N_A = "N/A"

SUPPLIERS = [
    "ZSU0026419", "ZSU0026947", "ZSU0027349", "ZSU0026820", "ZSU0027077",
    "ZSU0021807", "ZSU0026774", "ZSU0026985", "ZSU0025988", "ZSU0025911",
    "ZSU0024831", "ZSU0023634", "ITMD10793", "IN0000C228", "ZSU0022319",
    "ITMD10655", "ZSU0023710", "IT4392478", "IT4546699", "IT6341150",
    "IT8956414", "ITMD10689", "ITMD10693", "ITMD10698", "ITMD10704",
    "ITMD10708", "ITMD10732", "ITMD10738", "ITMD10740", "ITMD10761",
    "ITMD10798", "ITMD10844", "ITMD10855", "ITMD10877", "ITMD10890",
    "ITMD10907", "ITMD10915", "ITV0013495", "ITV0014522", "VN09048",
    "ITMD10487", "ITMD10790", "ITV0015479", "ITV0015501", "ITV0016082",
    "ITV0016303", "ITV0016632", "ITV0017811", "ITV0019351", "ZSU0022654",
    "ITMD10380", "ITMD10426", "ITMD10497", "ITMD10777", "ITMD10936",
    "ITV0013271", "ITMD10486", "ITMD10814", "ITV0014680", "ITV0015822",
    "ITV0020910", "ZSU0022315", "ITMD10696", "ITV0012912", "ITV0018726",
    "ITV0020409", "ITV0020884", "ZSU0022347", "ZSU0023195", "ITV0015622",
    "ZSU0022469", "ITV0014853", "ITV0019340", "ZSU0021583", "ZSU0024079",
    "ZSU0024054", "VN00174", "ITV0013022", "VN00138", "VN00151",
    "ITV0013952", "ITV0018586", "VN00119", "VN00173", "VN00339",
    "ITAP100065", "IN0000L023", "IN0000Z004", "IN00033383", "IN00033161",
    "IN0000C029", "IN0000J027",
]

COUNTRIES = ("IN10", "IT10", "VN10")
REPORTS = ("Vendor Rating", "Vendor Rating Only")

IMPORT_HEADERS = [
    "Supplier Code",
    "Supplier Name",
    "Org. Country",
    "Report Type",
    "VRGS - Publication date",
    "Vendor Rating Index",
    "IVR Quality",
    "Mese Osservazione",
    "Anno pubblicazione",
]

AUDIT_HEADERS = [
    "Supplier Code",
    "Org. Country",
    "Report Type",
    "Source File",
    "File Status",
    "Data Rows Found",
    "Notes",
]

REPORT_FIELDS = {
    "Vendor Rating": (
        "Org. Country",
        "VRGS - Publication date",
        "Vendor Rating Index",
    ),
    "Vendor Rating Only": (
        "Org. Country",
        "IVR Quality",
        "Mese Osservazione",
        "Anno pubblicazione",
    ),
}

FILE_PATTERN = re.compile(
    r"^(?P<supplier>[A-Z0-9]+) - "
    r"(?P<report>Vendor Rating(?: Only)?) - "
    r"(?P<country>IN10|IT10|VN10)"
    r"(?: \((?P<copy_number>\d+)\))?\.xlsx$",
    re.IGNORECASE,
)


def normalized_header(value: Any) -> str:
    """将表头统一为只含小写字母数字的形式，兼容换行和多余空格。"""
    if value is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(value).casefold())


def display_value(value: Any) -> Any:
    if value is None or (isinstance(value, str) and not value.strip()):
        return N_A
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return value
    return value


def aggregate_values(values: list[Any]) -> Any:
    """一个文件有多行时去重合并，仍保持一个文件对应一个输出行。"""
    cleaned: list[Any] = []
    seen: set[str] = set()
    for value in values:
        value = display_value(value)
        if value == N_A:
            continue
        key = str(value)
        if key not in seen:
            seen.add(key)
            cleaned.append(value)

    if not cleaned:
        return N_A
    if len(cleaned) == 1:
        return cleaned[0]
    return " | ".join(str(value) for value in cleaned)


def extract_supplier_name(text_values: list[str], supplier_code: str) -> str:
    pattern = re.compile(
        rf"Supplier is {re.escape(supplier_code)}\s*-\s*([^\r\n]+)",
        re.IGNORECASE,
    )
    for text in text_values:
        match = pattern.search(text)
        if match:
            return match.group(1).strip() or N_A
    return N_A


def choose_source_files(input_dir: Path) -> tuple[dict[tuple[str, str, str], Path], list[str]]:
    """建立源文件索引；重复文件优先选择不带 (2)/(3) 的版本。"""
    candidates: dict[tuple[str, str, str], list[tuple[int, Path]]] = defaultdict(list)
    ignored_files: list[str] = []

    for path in input_dir.glob("*.xlsx"):
        match = FILE_PATTERN.match(path.name)
        if not match:
            continue
        supplier = match.group("supplier").upper()
        country = match.group("country").upper()
        report = "Vendor Rating Only" if "only" in match.group("report").casefold() else "Vendor Rating"
        copy_number = int(match.group("copy_number") or 1)
        candidates[(supplier, country, report)].append((copy_number, path))

    selected: dict[tuple[str, str, str], Path] = {}
    for key, items in candidates.items():
        items.sort(key=lambda item: (item[0], -item[1].stat().st_mtime))
        selected[key] = items[0][1]
        ignored_files.extend(path.name for _, path in items[1:])
    return selected, ignored_files


def read_source_file(path: Path, supplier_code: str, report_type: str) -> dict[str, Any]:
    """读取一个源文件；找不到数据表时返回 N/A，而不是把筛选说明当数据。"""
    wanted_fields = REPORT_FIELDS[report_type]
    wanted_by_normalized = {normalized_header(name): name for name in wanted_fields}
    text_values: list[str] = []
    extracted_rows: list[dict[str, Any]] = []

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet in workbook.worksheets:
            # Power BI 导出的部分文件把 worksheet dimension 错写成 A1:A1。
            # read_only 模式会信任这个错误范围，必须重置后才能读取第 3 行后的数据。
            if hasattr(sheet, "reset_dimensions"):
                sheet.reset_dimensions()
            rows = list(sheet.iter_rows(values_only=True))
            for row in rows:
                for value in row:
                    if isinstance(value, str):
                        text_values.append(value)

            for row_index, row in enumerate(rows):
                header_positions: dict[str, int] = {}
                for column_index, value in enumerate(row):
                    normalized = normalized_header(value)
                    if normalized in wanted_by_normalized:
                        header_positions[wanted_by_normalized[normalized]] = column_index

                # 至少识别两个目标表头，避免把 Applied filters 误认为数据表。
                if len(header_positions) < 2:
                    continue

                for data_row in rows[row_index + 1:]:
                    extracted: dict[str, Any] = {}
                    row_has_data = False
                    for field_name, column_index in header_positions.items():
                        value = data_row[column_index] if column_index < len(data_row) else None
                        if value is not None and str(value).strip():
                            extracted[field_name] = display_value(value)
                            row_has_data = True
                    if row_has_data:
                        extracted_rows.append(extracted)
                break
    finally:
        workbook.close()

    return {
        "supplier_name": extract_supplier_name(text_values, supplier_code),
        "data_rows": extracted_rows,
        "data_rows_found": len(extracted_rows),
    }


def style_sheet(sheet, widths: dict[str, float]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 32

    header_to_column = {cell.value: cell.column for cell in sheet[1]}
    for header, width in widths.items():
        column = header_to_column.get(header)
        if column:
            sheet.column_dimensions[get_column_letter(column)].width = width

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=False)
            if isinstance(cell.value, (datetime, date)):
                cell.number_format = "yyyy-mm-dd"


def next_available_output(path: Path) -> Path:
    if not path.exists():
        return path
    index = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({index}){path.suffix}")
        if not candidate.exists():
            return candidate
        index += 1


def build_import_workbook(input_dir: Path, output_path: Path) -> Path:
    if not input_dir.is_dir():
        raise FileNotFoundError(f"输入目录不存在：{input_dir}")

    source_files, ignored_duplicates = choose_source_files(input_dir)
    workbook = Workbook()
    import_sheet = workbook.active
    import_sheet.title = "Import_Data"
    audit_sheet = workbook.create_sheet("Audit")
    import_sheet.append(IMPORT_HEADERS)
    audit_sheet.append(AUDIT_HEADERS)

    supplier_names: dict[str, str] = {}
    cached_results: dict[tuple[str, str, str], dict[str, Any]] = {}
    status_counts = defaultdict(int)
    import_row_count = 0

    # 先读取所有存在的文件，以便尽量补齐供应商名称。
    for key, path in source_files.items():
        supplier, _, report = key
        result = read_source_file(path, supplier, report)
        cached_results[key] = result
        if result["supplier_name"] != N_A:
            supplier_names.setdefault(supplier, result["supplier_name"])

    for supplier in SUPPLIERS:
        for country in COUNTRIES:
            for report in REPORTS:
                key = (supplier, country, report)
                path = source_files.get(key)

                if path is None:
                    result = {
                        "supplier_name": supplier_names.get(supplier, N_A),
                        "data_rows": [],
                        "data_rows_found": 0,
                    }
                    file_status = "Missing file"
                    notes = "Expected source file was not found"
                    source_name = N_A
                else:
                    result = cached_results[key]
                    file_status = "Has data" if result["data_rows_found"] else "No data"
                    notes = "" if result["data_rows_found"] else "Only filters/no table rows; data fields set to N/A"
                    source_name = path.name

                status_counts[file_status] += 1
                supplier_name = supplier_names.get(
                    supplier,
                    result.get("supplier_name", N_A),
                )
                source_data_rows = result.get("data_rows", []) or [{}]
                for values in source_data_rows:
                    import_sheet.append([
                        supplier,
                        supplier_name,
                        country,
                        report,
                        values.get("VRGS - Publication date", N_A),
                        values.get("Vendor Rating Index", N_A),
                        values.get("IVR Quality", N_A),
                        values.get("Mese Osservazione", N_A),
                        values.get("Anno pubblicazione", N_A),
                    ])
                    import_row_count += 1
                audit_sheet.append([
                    supplier,
                    country,
                    report,
                    source_name,
                    file_status,
                    result["data_rows_found"],
                    notes or N_A,
                ])

    style_sheet(import_sheet, {
        "Supplier Code": 17,
        "Supplier Name": 42,
        "Org. Country": 14,
        "Report Type": 22,
        "VRGS - Publication date": 24,
        "Vendor Rating Index": 22,
        "IVR Quality": 18,
        "Mese Osservazione": 22,
        "Anno pubblicazione": 22,
    })
    style_sheet(audit_sheet, {
        "Supplier Code": 17,
        "Org. Country": 14,
        "Report Type": 22,
        "Source File": 58,
        "File Status": 16,
        "Data Rows Found": 18,
        "Notes": 52,
    })

    output_path.parent.mkdir(parents=True, exist_ok=True)
    final_output = next_available_output(output_path)
    workbook.save(final_output)

    print("\n合并完成")
    print(f"输出文件：{final_output}")
    print(f"Import_Data 明细行数：{import_row_count}")
    print(f"有数据的来源文件：{status_counts['Has data']}")
    print(f"无数据（已填 N/A）的来源文件：{status_counts['No data']}")
    print(f"缺少（已填 N/A）的来源文件：{status_counts['Missing file']}")
    print(f"忽略的重复源文件：{len(ignored_duplicates)}")
    return final_output


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="合并 Vendor Rating 为系统导入 Excel")
    parser.add_argument(
        "--input",
        type=Path,
        default=DEFAULT_INPUT_DIR,
        help=f"源文件目录，默认：{DEFAULT_INPUT_DIR}",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_INPUT_DIR / DEFAULT_OUTPUT_NAME,
        help="输出 Excel 路径；文件已存在时自动生成 (2)/(3)",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    build_import_workbook(args.input, args.output)
