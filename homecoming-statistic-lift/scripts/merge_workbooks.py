import argparse
from collections import Counter
from copy import copy, deepcopy
from dataclasses import dataclass
from datetime import date, datetime
import json
from pathlib import Path
import re
from unicodedata import normalize
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.styles import Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet


PROGRAMS = ("机械", "机工", "智造", "成型", "型职贯", "机职贯")
CLASS_PATTERN = re.compile(rf"({'|'.join(PROGRAMS)})([0-9]+)班?")
COUNSELORS = dict.fromkeys(("机械", "智造", "机职贯"), "张奎永") | dict.fromkeys(("机工", "成型", "型职贯"), "邓庆富")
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
EXEMPT_TYPES = {"留校"}
DATE_FIELDS = ("离校时间", "拟返校时间")
CHECK_FIELDS = ("联系方式", *DATE_FIELDS, "辅导员")
FONT_NAME = "仿宋_GB2312"
DATE_FORMAT = 'm"月"d"日"'
DATE_PART = r"[\d零〇一二两三四五六七八九十]{1,3}"
DATE_TEXT = re.compile(rf"(?:(?P<year>\d{{4}})[年/.-])?(?P<month>{DATE_PART})[月/.-](?P<day>{DATE_PART})[日号]?")
DATE_DIGITS = dict(zip("零一二三四五六七八九", range(10))) | {"〇": 0, "两": 2}
EDGE = Side(style="thin", color="FF000000")
GRID = Border(left=EDGE, right=EDGE, top=EDGE, bottom=EDGE)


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
            if field in required or field in CHECK_FIELDS or field == "学号":
                columns[field] = cell.column
        if required <= columns.keys():
            return row[0].row, columns
    return None


def registration_fields(sheet, header, source):
    header_row, columns = header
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
    return columns, destination


def is_example(sheet, row, columns):
    serial = label(sheet.cell(row, columns["序号"]).value)
    name = label(sheet.cell(row, columns["姓名"]).value)
    class_name = label(sheet.cell(row, columns["班级"]).value)
    return serial.startswith(("示例", "样例")) or name.lower() == class_name.lower() == "xxx"


def read_registration(sheet, path):
    header = find_header(sheet)
    if header is None:
        return None

    source = f"{path.name} / {sheet.title}"
    columns, destination = registration_fields(sheet, header, source)

    students = []
    classes = set()
    first_data_row = header[0] + 2
    for row_number, row in enumerate(sheet.iter_rows(min_row=first_data_row, values_only=True), first_data_row):
        serial = label(row[columns["序号"] - 1])
        name = label(row[columns["姓名"] - 1])
        class_name = label(row[columns["班级"] - 1])
        kind = label(row[columns["类型"] - 1])
        contact = label(row[columns["联系方式"] - 1])
        if not name or is_example(sheet, row_number, columns):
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


def format_cell(cell, font_size=None):
    bold = font_size is None
    font = copy(cell.font)
    font.b = bold
    if font_size is not None:
        font.name = FONT_NAME
        font.sz = font_size
        font.scheme = None
        alignment = copy(cell.alignment)
        alignment.horizontal = alignment.vertical = "center"
        cell.alignment = alignment
    cell.font = font
    cell.border = GRID
    if isinstance(cell.value, CellRichText):
        for part in cell.value:
            if isinstance(part, TextBlock):
                part.font.b = bold
                if font_size is not None:
                    part.font.rFont = FONT_NAME
                    part.font.sz = font_size
                    part.font.scheme = None


def copy_cell(source, target):
    if source.data_type == "f":
        raise ValueError(f"{source.parent.title}!{source.coordinate} 含有公式，请用 Excel 或 WPS 原生复制")
    if source.hyperlink:
        target.hyperlink = copy(source.hyperlink)
    target.value = deepcopy(source.value) if isinstance(source.value, CellRichText) else source.value
    target.data_type = source.data_type
    copy_style(source, target)
    if source.comment:
        target.comment = copy(source.comment)


def date_number(part):
    if part.isdecimal():
        return int(part)
    if "十" in part:
        tens, units = part.split("十")
        return 10 * (DATE_DIGITS[tens] if tens else 1) + (DATE_DIGITS[units] if units else 0)
    return DATE_DIGITS[part]


def format_date(cell):
    value = cell.value
    if isinstance(value, date):
        cell.number_format = DATE_FORMAT
        return True

    match = DATE_TEXT.fullmatch(label(value))
    if match is None:
        return False
    year = match["year"]
    try:
        parsed_date = date(int(year) if year else 2000, date_number(match["month"]), date_number(match["day"]))
    except (ValueError, KeyError):
        return False
    if year:
        cell.value = parsed_date
        cell.number_format = DATE_FORMAT
    else:
        cell.value = f"{parsed_date.month}月{parsed_date.day}日"
    return True


def review_student(target, row, columns, destination, counselor=None):
    field_columns = columns | destination
    for field in ("姓名", "班级", "类型", "联系方式", "辅导员", *destination):
        cell = target.cell(row, field_columns[field])
        if isinstance(cell.value, (str, CellRichText)):
            original_type = cell.data_type
            text = str(cell.value)
            trimmed = text.strip() if field in destination else "".join(text.split())
            if trimmed != text:
                cell.value = trimmed or None
                if trimmed:
                    cell.data_type = original_type

    kind = label(target.cell(row, columns["类型"]).value)
    issues = {}
    if not kind:
        issues["类型"] = "未填"
    advisor = target.cell(row, columns["辅导员"])
    if not label(advisor.value):
        if counselor:
            advisor.value = counselor
        else:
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

    if kind in EXEMPT_TYPES:
        return kind, issues
    for field in DATE_FIELDS:
        cell = target.cell(row, columns[field])
        if not label(cell.value):
            issues[field] = "未填" if kind else "未填（类型待确认）"
        elif not format_date(cell):
            issues[field] = "日期须为某月某日"
    return kind, issues


def column_layout(sheet):
    return (
        sheet.sheet_format.baseColWidth,
        sheet.sheet_format.defaultColWidth,
        sorted((dim.min, dim.max, dim.width, dim.hidden) for dim in sheet.column_dimensions.values()),
    )


def paste_template(template, total, header_row, last_row, width, cols):
    for row in range(1, last_row + 1):
        dim = template.row_dimensions.get(row)
        if dim is not None:
            total.row_dimensions[row].height = dim.height
        for col, target_col in cols.items():
            source = template.cell(row, col)
            target = total.cell(row, target_col)
            if not isinstance(source, MergedCell):
                copy_cell(source, target)
            format_cell(target)

    for merged in template.merged_cells.ranges:
        if merged.min_row > last_row:
            continue
        if merged.max_row > last_row or merged.max_col > width:
            raise ValueError("模板的合并单元格跨出标题、表头或示例区域，请用 Excel 或 WPS 处理")
        target_cols = [cols[col] for col in range(merged.min_col, merged.max_col + 1) if col in cols]
        if not target_cols:
            continue
        # Keep a title anchored in the removed column when its merge spans the rest of the table.
        if merged.min_col not in cols and merged.max_row < header_row:
            source = template.cell(merged.min_row, merged.min_col)
            target = total.cell(merged.min_row, target_cols[0])
            copy_cell(source, target)
            format_cell(target)
        total.merge_cells(
            start_row=merged.min_row, end_row=merged.max_row,
            start_column=target_cols[0], end_column=target_cols[-1],
        )


def copy_example_dates(first, total, example_rows, columns):
    source = first.sheet
    header_row, _ = find_header(source)
    source_rows = (
        row for row in range(header_row + 2, first.students[0])
        if is_example(source, row, first.columns)
    )
    for row, source_row in zip(example_rows, source_rows):
        for field in DATE_FIELDS:
            source_cell = source.cell(source_row, first.columns[field])
            target = total.cell(row, columns[field])
            if source_cell.value is None or isinstance(target, MergedCell):
                continue
            if source_cell.data_type == "f":
                raise ValueError(f"{first.source} 的示例日期含有公式，请用 Excel 或 WPS 处理")
            target.value = source_cell.value
            if source_cell.is_date:
                target.number_format = DATE_FORMAT
            format_cell(target)


def paste_students(registration, total, rows, fields, width, font_size):
    source = registration.sheet
    source_fields = registration.columns | registration.destination
    id_col = source_fields.get("学号")
    advisor_col = source_fields["辅导员"]
    cols = {col: fields[field] for field, col in source_fields.items() if field not in ("假期去向", "学号")}
    for old_row, new_row in rows.items():
        for cell in source[old_row]:
            if isinstance(cell, MergedCell) or cell.column == id_col:
                continue
            if cell.column in cols:
                copy_cell(cell, total.cell(new_row, cols[cell.column]))
            elif cell.value is not None:
                raise ValueError(f"{registration.source} 的 {cell.coordinate} 属于未识别的列，请用 Excel 或 WPS 对齐字段")
        for col in range(1, width + 1):
            cell = total.cell(new_row, col)
            format_cell(cell, font_size)
            if cell.column == fields["具体地址"] and isinstance(cell.value, (str, CellRichText)):
                alignment = copy(cell.alignment)
                alignment.wrap_text = False
                alignment.shrink_to_fit = True
                cell.alignment = alignment

    for merged in source.merged_cells.ranges:
        old_rows = range(merged.min_row, merged.max_row + 1)
        if merged.min_col == merged.max_col == id_col or not any(row in rows for row in old_rows):
            continue
        if merged.min_col <= advisor_col <= merged.max_col:
            if merged.min_col != merged.max_col:
                raise ValueError(f"{registration.source} 的辅导员合并区域 {merged} 跨列，请用 Excel 或 WPS 确认姓名归属")
            advisor = source.cell(merged.min_row, advisor_col)
            for old_row in range(merged.min_row + 1, merged.max_row + 1):
                if old_row in rows:
                    target = total.cell(rows[old_row], fields["辅导员"])
                    copy_cell(advisor, target)
                    format_cell(target, font_size)
            continue
        target_rows = [rows[row] for row in old_rows if row in rows]
        target_cols = [cols[col] for col in range(merged.min_col, merged.max_col + 1) if col in cols]
        if (
            len(target_rows) != len(old_rows)
            or len(target_cols) != merged.max_col - merged.min_col + 1
            or target_cols != list(range(target_cols[0], target_cols[-1] + 1))
        ):
            raise ValueError(f"{registration.source} 的合并区域 {merged} 无法按表头映射，请用 Excel 或 WPS 处理")
        total.merge_cells(
            start_row=target_rows[0], end_row=target_rows[-1],
            start_column=target_cols[0], end_column=target_cols[-1],
        )


def merge_workbooks(paths, template_path=None):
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
    seen = {}
    for reg in registrations:
        if reg.class_name in seen:
            raise ValueError(f"{reg.class_name} 有多份原表，请选择版本：{seen[reg.class_name]}、{reg.source}")
        seen[reg.class_name] = reg.source

    if template_path is not None:
        workbook = load_workbook(template_path, rich_text=True)
        matches = [(sheet, header) for sheet in workbook.worksheets if (header := find_header(sheet))]
        if len(matches) != 1:
            raise ValueError("原模板须有一张可识别的去向登记表")
        template, header = matches[0]
    else:
        template = registrations[0].sheet
        workbook = template.parent
        header = find_header(template)

    template_columns, template_destination = registration_fields(template, header, template.title)
    template_width = max((*template_columns.values(), *template_destination.values()))
    id_col = template_columns.get("学号")
    retained = [col for col in range(1, template_width + 1) if col != id_col]
    col_map = {col: dest for dest, col in enumerate(retained, 1)}
    columns = {field: col_map[col] for field, col in template_columns.items() if field != "学号"}
    destination = {field: col_map[col] for field, col in template_destination.items()}
    width = len(retained)
    if columns["辅导员"] != width:
        raise ValueError("模板中辅导员须为最后一个汇总字段，请用 Excel 或 WPS 对齐字段")
    header_row = header[0]
    last_prefix_row = header_row + 1
    while last_prefix_row < template.max_row and is_example(template, last_prefix_row + 1, template_columns):
        last_prefix_row += 1
    first_body_row = last_prefix_row + 1
    font_size = template.cell(first_body_row, template_columns["姓名"]).font.sz or 11
    body_dimension = template.row_dimensions.get(first_body_row)
    row_height = template.sheet_format.defaultRowHeight
    if body_dimension is not None and body_dimension.height is not None:
        row_height = body_dimension.height
    template_layout = column_layout(template)
    total = workbook.create_sheet()
    total.sheet_format = copy(template.sheet_format)
    total.sheet_format.defaultRowHeight = row_height
    total.sheet_view.showGridLines = template.sheet_view.showGridLines
    total.sheet_view.zoomScale = template.sheet_view.zoomScale
    for key, dimension in template.column_dimensions.items():
        first_col, last_col = dimension.min, dimension.max
        if id_col is not None:
            if first_col == last_col == id_col:
                continue
            first_col -= first_col > id_col
            last_col -= last_col >= id_col
            key = get_column_letter(first_col)
        result = total.column_dimensions[key]
        result.min, result.max = first_col, last_col
        for attribute in ("width", "hidden", "bestFit", "outlineLevel", "collapsed"):
            setattr(result, attribute, getattr(dimension, attribute))
        if dimension.has_style:
            copy_style(dimension, result)
    paste_template(template, total, header_row, last_prefix_row, template_width, col_map)
    if template_path is not None:
        copy_example_dates(registrations[0], total, range(header_row + 2, first_body_row), columns)

    missing = []
    other_issues = []
    reversed_dates = []
    counts = Counter()
    different_widths = []
    stay_blank_columns = list(destination.values()) + [columns[field] for field in DATE_FIELDS]
    serial = 0
    row = first_body_row
    for registration in registrations:
        class_name = registration.class_name
        if column_layout(registration.sheet) != template_layout:
            different_widths.append(registration.source)
        rows = dict(zip(registration.students, range(row, row + len(registration.students))))
        paste_students(registration, total, rows, columns | destination, width, font_size)
        row += len(rows)
        counselor = COUNSELORS[CLASS_PATTERN.fullmatch(class_name)[1]]
        for target_row in rows.values():
            serial += 1
            counts[class_name] += 1
            total.cell(target_row, columns["序号"], serial)
            kind, issues = review_student(total, target_row, columns, destination, counselor)
            name = str(total.cell(target_row, columns["姓名"]).value)
            record = {"序号": serial, "班级": class_name, "姓名": name, "类型": kind}
            if issues:
                other_issues.append({**record, "问题": issues})
            if kind in EXEMPT_TYPES:
                for column in stay_blank_columns:
                    cell = total.cell(target_row, column)
                    if not isinstance(cell, MergedCell):
                        cell.value = None
                        cell.hyperlink = None
                continue
            if kind:
                blanks = [
                    field for field, column in destination.items()
                    if not label(total.cell(target_row, column).value)
                ]
                if blanks:
                    missing.append({**record, "缺失字段": blanks})
            departure, arrival = (total.cell(target_row, columns[field]).value for field in DATE_FIELDS)
            if isinstance(departure, date) and isinstance(arrival, date):
                departure = departure.date() if isinstance(departure, datetime) else departure
                arrival = arrival.date() if isinstance(arrival, datetime) else arrival
                if arrival < departure:
                    reversed_dates.append({**record, "问题": {"离返校时间": "拟返校日期早于离校日期，请核对年份"}})

    for sheet in list(workbook.worksheets):
        if sheet is not total:
            workbook.remove(sheet)
    total.title = "总表"

    return workbook, {
        "班级人数": dict(counts),
        "学生总数": serial,
        "去向缺填": missing,
        "其他填报问题": other_issues,
        "日期先后待核对": reversed_dates,
        "跳过的页签": skipped,
        "列宽与模板不同的来源": different_widths,
    }


def main():
    parser = argparse.ArgumentParser(description="将各班假期学生去向登记表汇总到同一张 Excel 工作表")
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--template", type=Path)
    parser.add_argument("inputs", type=Path, nargs="+")
    args = parser.parse_args()
    if args.output.suffix.lower() != ".xlsx":
        parser.error("输出文件名须以 .xlsx 结尾")
    if len(set(path.resolve() for path in args.inputs)) != len(args.inputs):
        parser.error("请勿重复提供同一个原表文件")

    try:
        workbook, report = merge_workbooks(args.inputs, args.template)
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
