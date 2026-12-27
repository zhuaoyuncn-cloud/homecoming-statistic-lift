import argparse
from collections import Counter
from copy import copy
from dataclasses import dataclass
from datetime import date
import json
from pathlib import Path
import re
from unicodedata import normalize
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.worksheet import Worksheet


PROGRAMS = ("机械", "机工", "智造", "成型", "型职贯", "机职贯")
CLASS_PATTERN = re.compile(rf"({'|'.join(PROGRAMS)})([0-9]+)班?")
FIELD_ALIASES = {
    "手机号码": "联系方式",
    "手机号": "联系方式",
    "联系电话": "联系方式",
    "离校日期": "离校时间",
    "拟返校日期": "拟返校时间",
    "返校日期": "拟返校时间",
    "返校时间": "拟返校时间",
}
DESTINATION_LABELS = {
    "省": "省",
    "省份": "省",
    "市": "市",
    "县(区)": "县（区）",
    "区县": "县（区）",
    "具体地址": "具体地址",
    "详细地址": "具体地址",
}
EXEMPT_TYPES = {"回家", "留校"}
DATE_FIELDS = ("离校时间", "拟返校时间")
CHECK_FIELDS = ("联系方式", *DATE_FIELDS, "辅导员")
FONT_NAME = "仿宋_GB2312"
DATE_FORMAT = 'm"月"d"日"'
DATE_TEXT = re.compile(r"(?:(?P<year>\d{4})[年/.-])?(?P<month>\d{1,2})[月/.-](?P<day>\d{1,2})日?")


@dataclass
class Registration:
    sheet: Worksheet
    source: str
    class_name: str
    students: list[int]
    columns: dict[str, int]
    destination: dict[str, int]

    def sort_key(self):
        program, number = CLASS_PATTERN.fullmatch(self.class_name).groups()
        return PROGRAMS.index(program), int(number)


def label(value):
    if value is None:
        return ""
    return "".join(normalize("NFKC", str(value)).split())


def find_header(sheet):
    required = {"序号", "姓名", "班级", "类型", "假期去向"}
    for row in sheet.iter_rows():
        columns = {}
        for cell in row:
            field = label(cell.value)
            if field.startswith("类型(") or field.startswith("去向类型"):
                field = "类型"
            field = FIELD_ALIASES.get(field, field)
            if field in required or field in CHECK_FIELDS:
                columns[field] = cell.column
        if required <= columns.keys():
            return row[0].row, columns
    return None


def read_registration(sheet, path):
    header = find_header(sheet)
    if header is None:
        return None

    header_row, columns = header
    source = f"{path.name} / {sheet.title}"
    missing_headers = [field for field in CHECK_FIELDS if field not in columns]
    if missing_headers:
        raise ValueError(f"{source} 缺少待核查的列：{'、'.join(missing_headers)}")
    if sheet.tables or sheet.data_validations.dataValidation or sheet.conditional_formatting:
        raise ValueError(f"{source} 含有 Excel 表格、数据验证或条件格式，请用 Excel 或 WPS 原生复制")

    destination = {}
    start_column = columns["假期去向"]
    for column in range(start_column, start_column + 4):
        field = DESTINATION_LABELS.get(label(sheet.cell(header_row + 1, column).value))
        if field:
            destination[field] = column
    if len(destination) != 4:
        raise ValueError(f"{source} 的假期去向表头无法确定省、市、县（区）和具体地址四列")

    students = []
    classes = set()
    first_data_row = header_row + 2
    for row_number, row in enumerate(sheet.iter_rows(min_row=first_data_row, values_only=True), first_data_row):
        serial = label(row[columns["序号"] - 1])
        name = label(row[columns["姓名"] - 1])
        class_name = label(row[columns["班级"] - 1])
        kind = label(row[columns["类型"] - 1])
        contact = label(row[columns["联系方式"] - 1])
        if not name or serial.startswith(("示例", "样例")):
            continue
        if name.lower() == class_name.lower() == "xxx":
            continue
        if not (class_name or kind or contact or serial.isdecimal()):
            continue
        if class_name:
            match = CLASS_PATTERN.fullmatch(class_name)
            if match is None:
                raise ValueError(f"{source} 有学生的班级格式无法识别，请核对班级列")
            classes.add("".join(match.groups()))
        students.append(row_number)

    if not students:
        raise ValueError(f"{source} 的表头下未识别到学生记录")
    if not classes:
        classes = {"".join(match) for match in CLASS_PATTERN.findall(label(path.stem))}
    if len(classes) != 1:
        raise ValueError(f"{source} 需要能确定唯一班级，请检查班级列和文件名")
    return Registration(sheet, source, classes.pop(), students, columns, destination)


def copy_style(source, target):
    for attribute in ("font", "fill", "border", "alignment", "number_format", "protection", "quotePrefix"):
        setattr(target, attribute, copy(getattr(source, attribute)))


def format_cell(cell, font_size):
    font = copy(cell.font)
    font.name = FONT_NAME
    font.sz = font_size
    font.scheme = None
    cell.font = font
    alignment = copy(cell.alignment)
    alignment.horizontal = alignment.vertical = "center"
    cell.alignment = alignment


def paste_block(source, target, offset, font_size, row_height):
    for row in source.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.data_type == "f":
                raise ValueError(f"{source.title}!{cell.coordinate} 含有公式，请用 Excel 或 WPS 原生复制")
            if cell.value is None and not (cell.has_style or cell.comment or cell.hyperlink):
                continue
            result = target.cell(cell.row + offset, cell.column)
            if cell.hyperlink:
                result.hyperlink = copy(cell.hyperlink)
            result.value = cell.value
            result.data_type = cell.data_type
            copy_style(cell, result)
            format_cell(result, font_size)
            if cell.comment:
                result.comment = copy(cell.comment)

    last_row = max(source.max_row, max(source.row_dimensions, default=0))
    for row in range(1, last_row + 1):
        dimension = source.row_dimensions.get(row)
        result = target.row_dimensions[row + offset]
        result.height = row_height
        if dimension is not None:
            result.hidden = dimension.hidden
            result.outlineLevel = dimension.outlineLevel
            result.collapsed = dimension.collapsed
            if dimension.has_style:
                copy_style(dimension, result)

    for merged in source.merged_cells.ranges:
        shifted = CellRange(str(merged))
        shifted.shift(row_shift=offset)
        target.merge_cells(str(shifted))
    return last_row


def format_date(cell):
    value = cell.value
    if isinstance(value, date):
        cell.number_format = DATE_FORMAT
        return True

    match = DATE_TEXT.fullmatch(label(value))
    if match is None:
        return False
    year = match["year"]
    month = int(match["month"])
    day = int(match["day"])
    try:
        # Validate dates without a stated year against a leap year. The year stays absent.
        parsed_date = date(int(year) if year else 2000, month, day)
    except ValueError:
        return False
    if year:
        cell.value = parsed_date
        cell.number_format = DATE_FORMAT
    else:
        cell.value = f"{month}月{day}日"
    return True


def review_student(target, row, columns, destination):
    field_columns = columns | destination
    for field in ("姓名", "班级", "类型", "联系方式", "辅导员", *destination):
        cell = target.cell(row, field_columns[field])
        if isinstance(cell.value, str):
            original_type = cell.data_type
            cell.value = cell.value.strip() if field in destination else "".join(cell.value.split())
            cell.data_type = original_type

    kind = label(target.cell(row, columns["类型"]).value)
    issues = {}
    if not kind:
        issues["类型"] = "未填"
    if not label(target.cell(row, columns["辅导员"]).value):
        issues["辅导员"] = "未填"

    phone = target.cell(row, columns["联系方式"])
    phone_value = phone.value
    if isinstance(phone_value, float) and phone_value.is_integer():
        phone_value = int(phone_value)
    if not label(phone_value):
        issues["手机号"] = "未填"
    elif re.fullmatch(r"[0-9]{11}", label(phone_value)) is None:
        issues["手机号"] = "须为11位数字"
    elif phone.data_type == "n":
        phone.number_format = "0"

    for field in DATE_FIELDS:
        cell = target.cell(row, columns[field])
        if not label(cell.value):
            if kind and kind != "留校":
                issues[field] = "未填"
        elif not format_date(cell):
            issues[field] = "日期须为某月某日"
    return kind, issues


def column_layout(sheet):
    return (
        sheet.sheet_format.baseColWidth,
        sheet.sheet_format.defaultColWidth,
        sorted((dim.min, dim.max, dim.width, dim.hidden) for dim in sheet.column_dimensions.values()),
    )


def merge_workbooks(paths):
    registrations = []
    skipped = []
    for path in paths:
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"请提供 .xlsx 原表：{path.name}")
        workbook = load_workbook(path, rich_text=True)
        count = len(registrations)
        for sheet in workbook.worksheets:
            registration = read_registration(sheet, path)
            if registration:
                registrations.append(registration)
            else:
                skipped.append(f"{path.name} / {sheet.title}")
        if len(registrations) == count:
            raise ValueError(f"{path.name} 中没有识别到假期去向登记表")

    registrations.sort(key=Registration.sort_key)
    workbook = Workbook()
    total = workbook.active
    total.title = "总表"
    first_registration = registrations[0]
    first = first_registration.sheet
    font_size = first.cell(first_registration.students[0], first_registration.columns["姓名"]).font.sz or 12
    row_height = max(18, font_size * 1.5)
    first_layout = column_layout(first)
    workbook.loaded_theme = first.parent.loaded_theme
    total.sheet_format = copy(first.sheet_format)
    total.sheet_format.defaultRowHeight = row_height
    total.sheet_view.showGridLines = first.sheet_view.showGridLines
    total.sheet_view.zoomScale = first.sheet_view.zoomScale
    for key, dimension in first.column_dimensions.items():
        result = total.column_dimensions[key]
        for attribute in ("width", "min", "max", "hidden", "bestFit", "outlineLevel", "collapsed"):
            setattr(result, attribute, getattr(dimension, attribute))
        if dimension.has_style:
            copy_style(dimension, result)

    missing = []
    other_issues = []
    counts = Counter()
    different_widths = []
    offset = 0
    serial = 0
    for registration in registrations:
        sheet = registration.sheet
        class_name = registration.class_name
        if column_layout(sheet) != first_layout:
            different_widths.append(registration.source)
        block_height = paste_block(sheet, total, offset, font_size, row_height)
        for row in registration.students:
            serial += 1
            counts[class_name] += 1
            target_row = row + offset
            columns = registration.columns
            destination = registration.destination
            serial_cell = total.cell(target_row, columns["序号"], serial)
            format_cell(serial_cell, font_size)
            kind, issues = review_student(total, target_row, columns, destination)
            name = str(total.cell(target_row, columns["姓名"]).value)
            record = {"序号": serial, "班级": class_name, "姓名": name, "类型": kind}
            if issues:
                other_issues.append({**record, "问题": issues})
            if kind and kind not in EXEMPT_TYPES:
                blanks = [
                    field for field, column in destination.items()
                    if not label(total.cell(target_row, column).value)
                ]
                if blanks:
                    missing.append({**record, "缺失字段": blanks})
        offset += block_height

    return workbook, {
        "班级人数": dict(counts),
        "学生总数": serial,
        "去向缺填": missing,
        "其他填报问题": other_issues,
        "跳过的页签": skipped,
        "列宽与首班不同的来源": different_widths,
    }


def main():
    parser = argparse.ArgumentParser(description="将各班假期学生去向登记表汇总到同一张 Excel 工作表")
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("inputs", type=Path, nargs="+")
    args = parser.parse_args()
    if args.output.suffix.lower() != ".xlsx":
        parser.error("输出文件名须以 .xlsx 结尾")
    if len(set(path.resolve() for path in args.inputs)) != len(args.inputs):
        parser.error("请勿重复提供同一个原表文件")

    try:
        workbook, report = merge_workbooks(args.inputs)
        stream = args.output.open("xb")
        try:
            with stream:
                workbook.save(stream)
        except Exception:
            args.output.unlink(missing_ok=True)
            raise
    except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
        parser.exit(1, f"汇总失败：{exc}\n")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
