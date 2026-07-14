from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime
import os
from pathlib import Path
import re
import uuid
import unicodedata
from typing import Any, Callable, Iterable

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter


SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}


# B 字段 → A 字段同义词列表（按优先级）。用于源、目标字段名不一致时的自动匹配。
FIELD_SYNONYMS: dict[str, list[str]] = {
    "OA支付单编码": ["C4单据编号", "单据编号", "支付单编号", "单号", "编号"],
    "付款日期": ["申请日期", "支付日期", "日期"],
    "摘要": ["用途摘要合并", "用途摘要", "摘要内容"],
    "金额": ["本币合计", "原币合计", "合计金额", "金额"],
    "收款单位户名": ["收款人", "户名", "收款单位名称"],
    "收款银行账号": ["收款银行账号", "银行账号", "账号"],
    "收款银行": ["供应商开户行", "开户行", "收款银行", "银行"],
    "付款账户": ["支付方式", "付款账户", "支付账户"],
    "NC单号": ["NC单号"],
    "转账备注": ["备注", "转账备注"],
    "备注": ["备注", "转账备注", "用途摘要合并"],
    "紧急程度": ["紧急程度"],
    "人员姓名": ["姓名", "人名", "联系人"],
    "联系电话": ["手机", "电话", "联系方式"],
    "地址": ["地址", "联系地址"],
}


class ExcelExporterError(Exception):
    """可直接展示给用户的业务错误。"""


@dataclass(frozen=True)
class HeaderSet:
    headers: list[str]
    columns: dict[str, int]


@dataclass(frozen=True)
class ExcelRecord:
    row_index: int
    key: str
    values: dict[str, Any]


@dataclass
class ExportSummary:
    """导出前预检查摘要，供 UI 展示以确认。"""
    selected_key_count: int
    total_source_rows: int
    target_duplicate_keys: list[str] = field(default_factory=list)
    skipped_key_count: int = 0
    actual_row_count: int = 0
    insertion_start_row: int = 0
    insertion_end_row: int = 0
    mapping_matched: int = 0
    mapping_total: int = 0
    output_path: str = ""
    target_existing_rows: int = 0


@dataclass(frozen=True)
class ExportResult:
    output_path: str
    exported_count: int
    first_output_row: int
    last_output_row: int
    skipped_target_dupes: int = 0


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip()


def normalize_header(value: Any) -> str:
    text = normalize_text(value).lower()
    return re.sub(r"[\s_\-—–·.()（）\[\]【】{}]+", "", text)


def _validate_excel_path(path: str | Path, label: str) -> Path:
    p = Path(path).expanduser()
    if not p.exists():
        raise ExcelExporterError(f"{label}不存在：{p}")
    if not p.is_file():
        raise ExcelExporterError(f"{label}不是文件：{p}")
    if p.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ExcelExporterError(
            f"{label}仅支持 .xlsx 或 .xlsm；旧版 .xls 请先在 Excel 中另存为 .xlsx。"
        )
    return p


def _load_workbook(path: Path, *, data_only: bool, read_only: bool = False):
    return load_workbook(
        path,
        data_only=data_only,
        read_only=read_only,
        keep_vba=path.suffix.lower() == ".xlsm",
        keep_links=True,
    )


def get_sheet_names(path: str | Path) -> list[str]:
    p = _validate_excel_path(path, "Excel 文件")
    # 使用公式文本而非缓存结果，保证去重和追加定位都忽略模板公式行。
    wb = _load_workbook(p, data_only=False, read_only=False)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def read_headers(
    path: str | Path,
    sheet_name: str,
    header_row: int,
    *,
    data_only: bool = True,
) -> HeaderSet:
    p = _validate_excel_path(path, "Excel 文件")
    if header_row < 1:
        raise ExcelExporterError("表头行必须大于等于 1。")

    wb = _load_workbook(p, data_only=data_only, read_only=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ExcelExporterError(f"工作表不存在：{sheet_name}")
        ws = wb[sheet_name]
        if header_row > ws.max_row:
            raise ExcelExporterError(
                f"表头行 {header_row} 超出工作表有效范围（最大行 {ws.max_row}）。"
            )
        return _read_headers_from_ws(ws, header_row)
    finally:
        wb.close()


def format_key(cell) -> str:
    """尽量按 Excel 显示形式保留 NO，尤其处理 00000 一类前导零格式。"""
    value = cell.value
    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.isoformat(sep=" ", timespec="seconds")
    if isinstance(value, date):
        return value.isoformat()

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and not value.is_integer():
            return normalize_text(value)

        integer = int(value)
        fmt = normalize_text(cell.number_format)
        if re.fullmatch(r"0+", fmt):
            return str(integer).zfill(len(fmt))
        return str(integer)

    return normalize_text(value)

def read_records(
    path: str | Path,
    sheet_name: str,
    header_row: int,
    key_header: str,
    *,
    allow_duplicates: bool = True,
    progress_callback: Callable[[int, int], None] | None = None,
) -> tuple[HeaderSet, list[ExcelRecord], dict[str, list[ExcelRecord]]]:
    """读取源表记录。一次 Workbook 加载即可完成表头解析与数据提取。

    内部使用非 read_only 模式打开（避免部分 xlsx 在 read_only 下无法
    正确读取合并单元格或缺少 <dimension> 标签的文件），并以 iter_rows
    批量遍历数据行，比逐格 cell() 调用快 5-10 倍。
    """
    p = _validate_excel_path(path, "源数据表")

    # ── 统一 Workbook 加载（非只读，保证合并单元格等格式正确） ──
    wb = _load_workbook(p, data_only=True, read_only=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ExcelExporterError(f"工作表不存在：{sheet_name}")
        ws = wb[sheet_name]

        header_set = _read_headers_from_ws(ws, header_row)
        if key_header not in header_set.columns:
            normalized = normalize_header(key_header)
            match = next(
                (h for h in header_set.columns if normalize_header(h) == normalized),
                None,
            )
            if match is None:
                raise ExcelExporterError(f"源表中不存在主键字段：{key_header}")
            key_header = match

        key_col = header_set.columns[key_header]
        data_start_row = header_row + 1
        sheet_max = ws.max_row or header_row
    # 注意：不在此处 close，下方用同一个 wb 继续读取数据
    except Exception:
        wb.close()
        raise

    total_rows = max(0, sheet_max - header_row)
    if total_rows <= 0:
        wb.close()
        raise ExcelExporterError(f"源表中没有数据行。")

    # ── 数据提取（在已打开的 Workbook 上用 iter_rows 批量读取） ──
    try:
        inv_col_map: dict[int, str] = {
            v: k for k, v in header_set.columns.items()
        }
        records: list[ExcelRecord] = []
        key_groups: dict[str, list[ExcelRecord]] = {}
        scanned = 0
        for row_cells in ws.iter_rows(min_row=data_start_row, values_only=False):
            if not row_cells or key_col > len(row_cells):
                continue
            row_num = row_cells[0].row
            scanned = max(scanned, row_num - data_start_row + 1)
            key_cell = row_cells[key_col - 1]
            key = format_key(key_cell)
            if not key:
                cb = progress_callback
                if cb is not None and (scanned % 500 == 0 or scanned >= total_rows):
                    cb(min(scanned, total_rows), total_rows)
                continue

            values: dict[str, Any] = {}
            n = len(row_cells)
            for ci in inv_col_map:
                values[inv_col_map[ci]] = (
                    row_cells[ci - 1].value if ci <= n else None
                )
            record = ExcelRecord(row_index=row_num, key=key, values=values)
            records.append(record)
            key_groups.setdefault(key, []).append(record)

            cb = progress_callback
            if cb is not None and (scanned % 500 == 0 or scanned >= total_rows):
                cb(min(scanned, total_rows), total_rows)

        if progress_callback is not None:
            progress_callback(total_rows, total_rows)
    finally:
        wb.close()

    if not allow_duplicates:
        duplicates = {k: rows for k, rows in key_groups.items() if len(rows) > 1}
        if duplicates:
            preview = "；".join(
                f"{key}（行 {', '.join(str(r.row_index) for r in rows)}）"
                for key, rows in list(duplicates.items())[:8]
            )
            suffix = "……" if len(duplicates) > 8 else ""
            raise ExcelExporterError(
                f"源表主键字段“{key_header}”存在重复单号：{preview}{suffix}"
            )

    if not records:
        raise ExcelExporterError(f"源表中没有读取到非空的“{key_header}”记录。")

    return header_set, records, key_groups


def get_target_existing_keys(
    path: str | Path,
    sheet_name: str,
    header_row: int,
    key_header: str,
    data_start_row: int,
) -> set[str]:
    """读取目标表中已存在的主键集合，用于导出前去重。

    使用非 read_only 模式打开，保证对缺少 <dimension> 标签的 xlsx 也能
    正确读取全部行（read_only 模式下部分文件 max_row=1，会漏读数据）。
    """
    p = _validate_excel_path(path, "目标表")
    wb = _load_workbook(p, data_only=True, read_only=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ExcelExporterError(f"目标表工作表不存在：{sheet_name}")
        ws = wb[sheet_name]

        # 复用 _read_headers_from_ws 定位主键列（兼容合并单元格）
        b_headers = _read_headers_from_ws(ws, header_row)
        match = next(
            (h for h in b_headers.columns
             if normalize_header(h) == normalize_header(key_header)),
            None,
        )
        if match is None:
            raise ExcelExporterError(f"目标表中不存在主键字段：{key_header}")
        key_col = b_headers.columns[match]

        # 用 iter_rows 批量读取数据行
        existing: set[str] = set()
        for (key_cell,) in ws.iter_rows(
            min_row=data_start_row,
            min_col=key_col,
            max_col=key_col,
            values_only=False,
        ):
            if not _is_real_value(key_cell.value):
                continue
            key = format_key(key_cell)
            if key:
                existing.add(key)
        return existing
    finally:
        wb.close()


def build_export_summary(
    a_path: str | Path,
    a_sheet: str,
    a_header_row: int,
    a_key_header: str,
    b_path: str | Path,
    b_sheet: str,
    b_header_row: int,
    b_key_header: str,
    data_start_row: int,
    selected_keys: set[str],
    field_mapping: dict[str, str | None],
    output_path: str,
    key_groups: dict[str, list[ExcelRecord]],
) -> ExportSummary:
    """生成导出预检查摘要，不实际写入文件。"""
    b_file = _validate_excel_path(b_path, "目标表")

    target_existing = get_target_existing_keys(
        b_file, b_sheet, b_header_row, b_key_header, data_start_row
    )

    chosen_keys = [key for key in key_groups if key in selected_keys]
    dupes = [k for k in chosen_keys if k in target_existing]
    clean_keys = [k for k in chosen_keys if k not in target_existing]

    total_rows = sum(len(key_groups.get(k, [])) for k in chosen_keys)
    actual_rows = sum(len(key_groups.get(k, [])) for k in clean_keys)
    skipped = len(dupes)

    mapped = sum(1 for v in field_mapping.values() if v is not None)

    # 计算追加起始行
    wb = _load_workbook(b_file, data_only=False, read_only=False)
    try:
        ws = wb[b_sheet]
        b_headers = _read_headers_from_ws(ws, b_header_row)
        last_existing = _find_last_occupied_row(ws, data_start_row)
        insertion_start = last_existing + 1
        target_existing_rows = _count_occupied_rows(
            ws, data_start_row, last_existing
        )
    finally:
        wb.close()

    return ExportSummary(
        selected_key_count=len(chosen_keys),
        total_source_rows=total_rows,
        target_duplicate_keys=dupes,
        skipped_key_count=skipped,
        actual_row_count=actual_rows,
        insertion_start_row=insertion_start,
        insertion_end_row=insertion_start + actual_rows - 1 if actual_rows > 0 else insertion_start - 1,
        mapping_matched=mapped,
        mapping_total=len(field_mapping),
        output_path=output_path,
        target_existing_rows=target_existing_rows,
    )


def _read_headers_from_ws(ws, header_row: int) -> HeaderSet:
    if header_row < 1 or header_row > ws.max_row:
        raise ExcelExporterError(
            f"表头行 {header_row} 不在工作表有效范围 1～{ws.max_row} 内。"
        )

    headers: list[str] = []
    columns: dict[str, int] = {}
    normalized_seen: dict[str, str] = {}

    for col in range(1, ws.max_column + 1):
        name = normalize_text(ws.cell(header_row, col).value)
        if not name:
            continue
        normalized = normalize_header(name)
        if normalized in normalized_seen:
            raise ExcelExporterError(
                f"表头存在重复字段：{normalized_seen[normalized]!r} 与 {name!r}。"
            )
        normalized_seen[normalized] = name
        headers.append(name)
        columns[name] = col

    if not headers:
        raise ExcelExporterError(f"第 {header_row} 行没有读取到字段。")
    return HeaderSet(headers=headers, columns=columns)


def _is_real_value(value: Any) -> bool:
    """判断单元格是否为真实数据（非空、非公式）。"""
    if value is None:
        return False
    if isinstance(value, str) and value.startswith("="):
        return False
    return True


def _find_last_occupied_row(ws, data_start_row: int) -> int:
    """从已创建的单元格中定位最后一行，避免工作表尾部样式扩展扫描。"""
    return max(
        (
            row for (row, _), cell in ws._cells.items()
            if row >= data_start_row and _is_real_value(cell.value)
        ),
        default=data_start_row - 1,
    )


def _count_occupied_rows(ws, data_start_row: int, last_row: int) -> int:
    if last_row < data_start_row:
        return 0
    return len({
        row
        for (row, _), cell in ws._cells.items()
        if data_start_row <= row <= last_row and _is_real_value(cell.value)
    })


def build_auto_mapping(
    a_headers: Iterable[str],
    b_headers: Iterable[str],
    a_key_header: str,
    b_key_header: str,
) -> dict[str, str | None]:
    """先按同名字段匹配；未命中时使用 FIELD_SYNONYMS 同义词列表。"""
    a_list = list(a_headers)
    normalized_a: dict[str, str] = {
        normalize_header(header): header for header in a_list
    }

    mapping: dict[str, str | None] = {}
    for b_header in b_headers:
        if b_header == b_key_header:
            mapping[b_header] = a_key_header
            continue

        # 1. 同名规范化匹配
        norm_b = normalize_header(b_header)
        if norm_b in normalized_a:
            mapping[b_header] = normalized_a[norm_b]
            continue

        # 2. 精确同义词匹配
        matched = False
        for synonym in FIELD_SYNONYMS.get(b_header, []):
            norm_syn = normalize_header(synonym)
            if norm_syn in normalized_a:
                mapping[b_header] = normalized_a[norm_syn]
                matched = True
                break
            for a_header in a_list:
                if normalize_header(a_header) == norm_syn:
                    mapping[b_header] = a_header
                    matched = True
                    break
            if matched:
                break

        # 3. 模糊同义词匹配（B 表头包含同义词 key，如 "转账备注\n（银行回单上显示）"）
        if not matched:
            for syn_key, synonyms in FIELD_SYNONYMS.items():
                norm_syn_key = normalize_header(syn_key)
                if norm_syn_key not in norm_b and not norm_b.startswith(norm_syn_key):
                    continue
                for synonym in synonyms:
                    norm_syn = normalize_header(synonym)
                    if norm_syn in normalized_a:
                        mapping[b_header] = normalized_a[norm_syn]
                        matched = True
                        break
                    for a_header in a_list:
                        if normalize_header(a_header) == norm_syn:
                            mapping[b_header] = a_header
                            matched = True
                            break
                    if matched:
                        break
                if matched:
                    break

        if not matched:
            mapping[b_header] = None
    return mapping


def _copy_template_row(
    ws,
    source_row: int,
    target_row: int,
    max_col: int,
    *,
    template_merges: list[tuple[int, int]] | None = None,
) -> None:
    if source_row == target_row:
        return

    source_dim = ws.row_dimensions[source_row]
    target_dim = ws.row_dimensions[target_row]
    target_dim.height = source_dim.height
    target_dim.hidden = source_dim.hidden
    target_dim.outlineLevel = source_dim.outlineLevel

    for col in range(1, max_col + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)

        if source.has_style:
            target._style = source._style
        target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy(source.alignment)
        if source.protection:
            target.protection = copy(source.protection)

        if source.comment is not None:
            target.comment = copy(source.comment)
        if source.hyperlink is not None:
            target._hyperlink = copy(source.hyperlink)

        value = source.value
        if isinstance(value, str) and value.startswith("="):
            try:
                target.value = Translator(
                    value, origin=source.coordinate
                ).translate_formula(target.coordinate)
            except Exception as exc:
                raise ExcelExporterError(
                    f"无法平移模板公式 {source.coordinate} 到 {target.coordinate}：{exc}"
                ) from exc
        else:
            target.value = copy(value)

    # 平移合并单元格区域
    row_shift = target_row - source_row
    if template_merges is not None:
        existing = {str(rng) for rng in ws.merged_cells.ranges}
        for m_min_col, m_max_col in template_merges:
            new_range = (
                f"{get_column_letter(m_min_col)}{source_row + row_shift}:"
                f"{get_column_letter(m_max_col)}{source_row + row_shift}"
            )
            if new_range not in existing:
                ws.merge_cells(new_range)
                existing.add(new_range)
    else:
        existing = {str(rng) for rng in ws.merged_cells.ranges}
        for merged in list(ws.merged_cells.ranges):
            if merged.min_row == source_row and merged.max_row == source_row:
                new_range = (
                    f"{get_column_letter(merged.min_col)}{merged.min_row + row_shift}:"
                    f"{get_column_letter(merged.max_col)}{merged.max_row + row_shift}"
                )
                if new_range not in existing:
                    ws.merge_cells(new_range)
                    existing.add(new_range)


def _extend_data_validations(
    ws,
    template_row: int,
    first_row: int,
    last_row: int,
    max_col: int,
) -> None:
    if last_row < first_row:
        return

    validations = getattr(ws, "data_validations", None)
    if validations is None:
        return

    for validation in validations.dataValidation:
        for col in range(1, max_col + 1):
            source_coord = f"{get_column_letter(col)}{template_row}"
            try:
                contains_source = source_coord in validation.cells
            except Exception:
                contains_source = False
            if contains_source:
                validation.add(
                    f"{get_column_letter(col)}{first_row}:"
                    f"{get_column_letter(col)}{last_row}"
                )


def export_selected_records(
    *,
    a_path: str | Path,
    a_sheet: str,
    a_header_row: int,
    a_key_header: str,
    b_path: str | Path,
    b_sheet: str,
    b_header_row: int,
    b_key_header: str,
    data_start_row: int,
    selected_keys: Iterable[str],
    field_mapping: dict[str, str | None],
    output_path: str | Path,
    key_groups: dict[str, list[ExcelRecord]] | None = None,
    skip_target_dupes: bool = True,
    overwrite: bool = False,
    progress_callback: Callable[[int, int], None] | None = None,
) -> ExportResult:
    """导出选中记录到目标表，追加在已有数据之后。

    key_groups 可从 read_records 获取，如果不传则重新读取。
    skip_target_dupes=True 时跳过目标表中已存在的主键。
    """
    a_file = _validate_excel_path(a_path, "源数据表")
    b_file = _validate_excel_path(b_path, "目标表")
    out_file = Path(output_path).expanduser()

    if out_file.resolve() == b_file.resolve():
        raise ExcelExporterError("输出文件不能覆盖原始目标模板，请选择新的文件名。")
    if out_file.resolve() == a_file.resolve():
        raise ExcelExporterError("输出文件不能覆盖原始源数据文件。")
    if out_file.exists() and not overwrite:
        raise ExcelExporterError("输出文件已存在，请确认后再覆盖。")
    if out_file.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ExcelExporterError("输出文件必须为 .xlsx 或 .xlsm。")
    if b_file.suffix.lower() == ".xlsm" and out_file.suffix.lower() != ".xlsm":
        raise ExcelExporterError("目标表是 .xlsm 文件，输出也必须使用 .xlsm 扩展名。")
    if data_start_row <= b_header_row:
        raise ExcelExporterError("数据起始行必须位于目标表表头行之后。")

    requested_keys = list(
        dict.fromkeys(normalize_text(key) for key in selected_keys if normalize_text(key))
    )
    if not requested_keys:
        raise ExcelExporterError("尚未选择任何单号。")

    # 仅当调用方未提供 key_groups 时才重新读取源文件。
    if not key_groups:
        _, _, key_groups = read_records(
            a_file, a_sheet, a_header_row, a_key_header, allow_duplicates=True
        )

    all_source_keys = set(key_groups.keys())
    missing = [key for key in requested_keys if key not in all_source_keys]
    if missing:
        preview = "、".join(missing[:10])
        suffix = "……" if len(missing) > 10 else ""
        raise ExcelExporterError(f"以下单号在源表中不存在：{preview}{suffix}")

    wb = _load_workbook(b_file, data_only=False, read_only=False)
    try:
        if b_sheet not in wb.sheetnames:
            raise ExcelExporterError(f"目标表工作表不存在：{b_sheet}")
        ws = wb[b_sheet]
        b_headers = _read_headers_from_ws(ws, b_header_row)

        if b_key_header not in b_headers.columns:
            raise ExcelExporterError(f"目标表中不存在主键字段：{b_key_header}")

        effective_mapping = dict(field_mapping)
        effective_mapping[b_key_header] = a_key_header

        invalid_b = [field for field in effective_mapping if field not in b_headers.columns]
        if invalid_b:
            raise ExcelExporterError(
                "映射中含有目标表不存在的字段：" + "、".join(invalid_b)
            )

        # 按源表原始出现顺序展开选中的主键，保证输出稳定。
        ordered_keys = [key for key in key_groups if key in requested_keys]
        all_source_records = [
            record for key in ordered_keys for record in key_groups[key]
        ]

        a_headers = set(all_source_records[0].values.keys()) if all_source_records else set()
        invalid_a = sorted(
            {
                source
                for source in effective_mapping.values()
                if source is not None and source not in a_headers
            }
        )
        if invalid_a:
            raise ExcelExporterError(
                "映射中含有源表不存在的字段：" + "、".join(invalid_a)
            )

        mapped_fields = {
            target: source
            for target, source in effective_mapping.items()
            if source is not None
        }
        if not mapped_fields:
            raise ExcelExporterError("没有任何有效字段映射。")

        # 目标去重：直接从已打开的 ws 读取已有主键（避免二次打开文件）。
        skipped = 0
        if skip_target_dupes:
            b_key_col = b_headers.columns[b_key_header]
            target_existing: set[str] = set()
            for (kc,) in ws.iter_rows(
                min_row=data_start_row,
                min_col=b_key_col,
                max_col=b_key_col,
                values_only=False,
            ):
                if _is_real_value(kc.value):
                    key = format_key(kc)
                    if key:
                        target_existing.add(key)

            duplicate_keys = [k for k in ordered_keys if k in target_existing]
            if duplicate_keys:
                # 跳过重复 key 对应的记录
                filtered = [
                    r for r in all_source_records if r.key not in target_existing
                ]
                skipped = len(all_source_records) - len(filtered)
                all_source_records = filtered
            if not all_source_records:
                raise ExcelExporterError(
                    f"所选 {len(requested_keys)} 个单号均已在目标表中存在，无需导出。"
                )

        # 找到插入位置
        template_row = data_start_row
        # ws.max_column may be 16384 solely because of far-right formatting.
        # Export only the real table columns identified from the header row.
        max_col = max(b_headers.columns.values())
        last_existing_row = _find_last_occupied_row(ws, data_start_row)
        insertion_start_row = last_existing_row + 1
        last_output_row = insertion_start_row + len(all_source_records) - 1

        # 序号自动续编
        mapped_field_set = set(mapped_fields.keys())
        auto_seq: tuple[int, int] | None = None
        if "序号" in b_headers.columns and "序号" not in mapped_field_set:
            seq_col = b_headers.columns["序号"]
            max_seq = 0
            for row in range(data_start_row, insertion_start_row):
                val = ws.cell(row, seq_col).value
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    max_seq = max(max_seq, int(val))
            auto_seq = (seq_col, max_seq + 1)

        # 预计算模板行的合并单元格区域；写入循环中复用，避免每行重复扫描。
        template_merges: list[tuple[int, int]] = [
            (m.min_col, m.max_col)
            for m in ws.merged_cells.ranges
            if m.min_row == template_row and m.max_row == template_row
        ]

        total_records = len(all_source_records)
        for offset, record in enumerate(all_source_records):
            target_row = insertion_start_row + offset
            _copy_template_row(
                ws, template_row, target_row, max_col,
                template_merges=template_merges,
            )

            # 清理未映射的非公式单元格
            for b_header in b_headers.headers:
                if b_header in mapped_field_set:
                    continue
                col = b_headers.columns[b_header]
                cell = ws.cell(target_row, col)
                if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                    cell.value = None

            for b_header, a_header in mapped_fields.items():
                target_col = b_headers.columns[b_header]
                if a_header == a_key_header:
                    value = record.key
                else:
                    value = record.values.get(a_header)
                ws.cell(target_row, target_col).value = value

            if auto_seq is not None:
                ws.cell(target_row, auto_seq[0]).value = auto_seq[1] + offset

            if progress_callback is not None:
                progress_callback(offset + 1, total_records)

        _extend_data_validations(
            ws,
            template_row=template_row,
            first_row=insertion_start_row,
            last_row=last_output_row,
            max_col=max_col,
        )

        out_file.parent.mkdir(parents=True, exist_ok=True)
        temp_file = out_file.with_name(
            f".{out_file.stem}.{uuid.uuid4().hex}.tmp{out_file.suffix}"
        )
        try:
            wb.save(temp_file)
            os.replace(temp_file, out_file)
        finally:
            if temp_file.exists():
                temp_file.unlink()
    finally:
        wb.close()

    return ExportResult(
        output_path=str(out_file),
        exported_count=len(all_source_records),
        first_output_row=insertion_start_row,
        last_output_row=last_output_row,
        skipped_target_dupes=skipped,
    )
