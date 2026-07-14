from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from excel_exporter import (
    export_selected_records,
    read_records,
    build_export_summary,
    get_target_existing_keys,
    build_auto_mapping,
)


def make_sample_files(folder: Path):
    a_path = folder / "A.xlsx"
    b_path = folder / "B.xlsx"
    out_path = folder / "B_已填充.xlsx"

    a_wb = Workbook()
    a_ws = a_wb.active
    a_ws.title = "数据"
    a_ws.append(["单号", "姓名", "手机", "年龄", "内部备注"])
    a_ws.append([1, "张三", "13800000001", 24, "已核验"])
    a_ws["A2"].number_format = "0000"
    a_ws.append(["0002", "李四", "13800000002", 25, "忽略"])
    a_ws.append(["0003", "王五", "13800000003", 26, "忽略"])
    # 重复主键测试
    a_ws.append(["0003", "王五2", "13800000004", 27, "重复行"])
    a_wb.save(a_path)

    b_wb = Workbook()
    b_ws = b_wb.active
    b_ws.title = "提交表"
    b_ws.append(["单号", "人员姓名", "联系电话", "地址", "单号长度"])
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="999999")
    for cell in b_ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        cell.alignment = Alignment(horizontal="center")

    for cell in b_ws[2]:
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_ws["E2"] = '=IF(A2="","",LEN(A2))'
    b_wb.save(b_path)
    return a_path, b_path, out_path


def test_basic_export():
    """基本导出：同名映射，无重复主键。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path, b_path, out_path = make_sample_files(folder)

        _, records, key_groups = read_records(
            a_path, "数据", 1, "单号", allow_duplicates=True
        )

        mapping = build_auto_mapping(
            ["单号", "姓名", "手机", "年龄", "内部备注"],
            ["单号", "人员姓名", "联系电话", "地址", "单号长度"],
            "单号", "单号",
        )

        result = export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="提交表", b_header_row=1, b_key_header="单号",
            data_start_row=2,
            selected_keys=["0001", "0003"],
            field_mapping=mapping,
            output_path=out_path,
            key_groups=key_groups,
        )

        assert result.exported_count == 3  # 0001 + 0003(2 rows)
        wb = load_workbook(out_path, data_only=False)
        ws = wb["提交表"]
        assert ws["A2"].value == "0001"
        assert ws["B2"].value == "张三"
        assert ws["A3"].value == "0003"
        assert ws["B3"].value == "王五"
        assert ws["A4"].value == "0003"
        assert ws["B4"].value == "王五2"
        assert ws["E3"].value == '=IF(A3="","",LEN(A3))'
        wb.close()
    print("test_basic_export: PASSED")


def test_target_dupe_skip():
    """目标去重：目标已存在主键时跳过。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path, b_path, out_path = make_sample_files(folder)

        _, _, key_groups = read_records(
            a_path, "数据", 1, "单号", allow_duplicates=True
        )

        # 先写一条到目标让它已有数据
        mapping = build_auto_mapping(
            ["单号", "姓名", "手机", "年龄", "内部备注"],
            ["单号", "人员姓名", "联系电话", "地址", "单号长度"],
            "单号", "单号",
        )
        first_export = export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="提交表", b_header_row=1, b_key_header="单号",
            data_start_row=2,
            selected_keys=["0001"],
            field_mapping=mapping,
            output_path=out_path,
            key_groups=key_groups,
        )
        assert first_export.exported_count == 1

        # 再次导出，包含已存在的 0001
        result = export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=out_path, b_sheet="提交表", b_header_row=1, b_key_header="单号",
            data_start_row=2,
            selected_keys=["0001", "0002", "0003"],
            field_mapping=mapping,
            output_path=folder / "B_已填充2.xlsx",
            key_groups=key_groups,
        )
        assert result.exported_count == 3  # 0002 + 0003(2 rows) — 0001 skipped
        assert result.skipped_target_dupes == 1
    print("test_target_dupe_skip: PASSED")


def test_export_summary():
    """导出摘要：数据正确性。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path, b_path, out_path = make_sample_files(folder)

        _, _, key_groups = read_records(
            a_path, "数据", 1, "单号", allow_duplicates=True
        )

        mapping = build_auto_mapping(
            ["单号", "姓名", "手机", "年龄", "内部备注"],
            ["单号", "人员姓名", "联系电话", "地址", "单号长度"],
            "单号", "单号",
        )

        summary = build_export_summary(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="提交表", b_header_row=1, b_key_header="单号",
            data_start_row=2,
            selected_keys={"0001", "0003"},
            field_mapping=mapping,
            output_path=str(out_path),
            key_groups=key_groups,
        )
        assert summary.selected_key_count == 2
        assert summary.total_source_rows == 3  # 0001(1) + 0003(2)
        assert summary.mapping_matched == 3  # 单号, 人员姓名→姓名, 联系电话→手机
        assert summary.mapping_total == 5
        assert summary.insertion_start_row == 2
    print("test_export_summary: PASSED")


def test_target_existing_keys():
    """目标已存在主键：检测正确。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path, b_path, out_path = make_sample_files(folder)

        _, _, key_groups = read_records(a_path, "数据", 1, "单号", allow_duplicates=True)
        mapping = build_auto_mapping(
            ["单号", "姓名", "手机", "年龄", "内部备注"],
            ["单号", "人员姓名", "联系电话", "地址", "单号长度"],
            "单号", "单号",
        )
        export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="提交表", b_header_row=1, b_key_header="单号",
            data_start_row=2, selected_keys=["0001"],
            field_mapping=mapping, output_path=out_path, key_groups=key_groups,
        )

        existing = get_target_existing_keys(
            out_path, "提交表", 1, "单号", 2
        )
        assert "0001" in existing
        assert "0002" not in existing
    print("test_target_existing_keys: PASSED")


def test_formatted_target_key_and_source_order():
    """目标主键前导零去重，且输出始终遵循源表行顺序。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path = folder / "A.xlsx"
        b_path = folder / "B.xlsx"
        out_path = folder / "out.xlsx"

        a_wb = Workbook()
        a_ws = a_wb.active
        a_ws.title = "数据"
        a_ws.append(["单号", "名称"])
        a_ws.append([1, "第一条"])
        a_ws["A2"].number_format = "0000"
        a_ws.append([2, "第二条"])
        a_ws["A3"].number_format = "0000"
        a_wb.save(a_path)

        b_wb = Workbook()
        b_ws = b_wb.active
        b_ws.title = "目标"
        b_ws.append(["单号", "名称"])
        b_ws.append([1, "已有记录"])
        b_ws["A2"].number_format = "0000"
        b_wb.save(b_path)

        _, _, key_groups = read_records(a_path, "数据", 1, "单号")
        result = export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="目标", b_header_row=1, b_key_header="单号",
            data_start_row=2,
            # 故意传入反序，输出仍应按源表顺序处理；0001 还应被跳过。
            selected_keys=["0002", "0001"],
            field_mapping={"单号": "单号", "名称": "名称"},
            output_path=out_path, key_groups=key_groups,
        )
        assert result.exported_count == 1
        assert result.skipped_target_dupes == 1
        wb = load_workbook(out_path, data_only=False)
        ws = wb["目标"]
        assert ws["A2"].value == 1
        assert ws["A3"].value == "0002"
        wb.close()
    print("test_formatted_target_key_and_source_order: PASSED")


def test_append_preserves_non_key_content_and_single_validation():
    """追加不得覆盖主键为空的已有内容，单行追加也应保留下拉验证。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path = folder / "A.xlsx"
        b_path = folder / "B.xlsx"
        out_path = folder / "out.xlsx"

        a_wb = Workbook()
        a_ws = a_wb.active
        a_ws.title = "数据"
        a_ws.append(["单号", "名称"])
        a_ws.append(["0001", "新记录"])
        a_wb.save(a_path)

        b_wb = Workbook()
        b_ws = b_wb.active
        b_ws.title = "目标"
        b_ws.append(["单号", "名称"])
        b_ws["B2"] = "模板行"
        validation = DataValidation(type="list", formula1='"是,否"')
        b_ws.add_data_validation(validation)
        validation.add("A2")
        # 主键为空但内容存在，必须被视为已占用，不能覆盖。
        b_ws["B3"] = "已有说明，不可覆盖"
        b_wb.save(b_path)

        _, _, key_groups = read_records(a_path, "数据", 1, "单号")
        result = export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="目标", b_header_row=1, b_key_header="单号",
            data_start_row=2, selected_keys=["0001"],
            field_mapping={"单号": "单号", "名称": "名称"},
            output_path=out_path, key_groups=key_groups,
        )
        assert result.first_output_row == 4
        wb = load_workbook(out_path, data_only=False)
        ws = wb["目标"]
        assert ws["B3"].value == "已有说明，不可覆盖"
        assert ws["A4"].value == "0001"
        assert any("A4" in validation.cells for validation in ws.data_validations.dataValidation)
        wb.close()
    print("test_append_preserves_non_key_content_and_single_validation: PASSED")


def test_export_ignores_far_right_formatting():
    """远端样式会使 ws.max_column=16384，但不应被复制到导出行。"""
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        a_path = folder / "A.xlsx"
        b_path = folder / "B.xlsx"
        out_path = folder / "out.xlsx"

        a_wb = Workbook()
        a_ws = a_wb.active
        a_ws.title = "数据"
        a_ws.append(["单号", "名称"])
        a_ws.append(["NEW", "新记录"])
        a_wb.save(a_path)

        b_wb = Workbook()
        b_ws = b_wb.active
        b_ws.title = "目标"
        b_ws.append(["单号", "名称"])
        b_ws.append(["OLD", "已有记录"])
        # 常见的 Excel 格式残留：实际表只有两列，但远端列被设置了样式。
        b_ws.cell(2, 16384).number_format = "@"
        b_wb.save(b_path)

        _, _, key_groups = read_records(a_path, "数据", 1, "单号")
        result = export_selected_records(
            a_path=a_path, a_sheet="数据", a_header_row=1, a_key_header="单号",
            b_path=b_path, b_sheet="目标", b_header_row=1, b_key_header="单号",
            data_start_row=2, selected_keys=["NEW"],
            field_mapping={"单号": "单号", "名称": "名称"},
            output_path=out_path, key_groups=key_groups,
        )
        assert result.first_output_row == 3
        wb = load_workbook(out_path, data_only=False)
        ws = wb["目标"]
        assert ws["A3"].value == "NEW"
        assert not ws.cell(3, 16384).has_style
        wb.close()
    print("test_export_ignores_far_right_formatting: PASSED")


if __name__ == "__main__":
    test_basic_export()
    test_target_dupe_skip()
    test_export_summary()
    test_target_existing_keys()
    test_formatted_target_key_and_source_order()
    test_append_preserves_non_key_content_and_single_validation()
    test_export_ignores_far_right_formatting()
    print("\nAll tests passed.")
