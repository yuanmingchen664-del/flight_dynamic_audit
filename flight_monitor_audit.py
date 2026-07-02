#!/usr/bin/env python3
"""Audit flight dynamic maintenance workbooks and export classified findings."""

from __future__ import annotations

import argparse
import contextlib
import io
import sys
from dataclasses import dataclass
from datetime import datetime, time, timedelta
from functools import lru_cache
from pathlib import Path
from typing import Any, Iterable

import openpyxl
import xlrd
from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_COLUMNS = [
    "源行号",
    "航班日期",
    "航班号",
    "性质",
    "机型",
    "机号",
    "起飞站",
    "落地站",
    "计飞",
    "实飞",
    "计达",
    "实达",
    "航班延误",
    "备注",
]

TIME_NODE_COLUMNS = [
    "计飞",
    "预飞",
    "COBT",
    "TOBT",
    "CTOT",
    "机放",
    "通知上客",
    "开始上客",
    "关客舱门",
    "关货舱门",
    "晚关舱门",
    "Acars撤轮档",
    "实际撤轮档",
    "推出",
    "滑出",
    "Acars起",
    "实飞",
    "局达",
    "计达",
    "预达",
    "Acars达",
    "实达",
    "滑入",
    "开客舱门",
]

REQUIRED_ORIGIN_COLUMNS = ["通知上客", "开始上客", "关客舱门", "关货舱门"]
REQUIRED_ALL_COLUMNS = ["关客舱门", "推出", "滑出", "滑入", "开客舱门"]
EXCLUDED_NATURES = {"滑回", "训练"}
DEFAULT_DOMESTIC_TAXI_MINUTES = 10
DEFAULT_FOREIGN_TAXI_MINUTES = 30
DEFAULT_TAXI_BY_ICAO = {
    "UCFO": 10,
    "UHWW": 10,
    "UTDL": 10,
    "VTBS": 20,
    "VTCC": 15,
    "VVCS": 10,
    "VVNB": 10,
    "VVTS": 10,
    "ZBAD": 20,
    "ZBHH": 15,
    "ZBLA": 10,
    "ZBSJ": 15,
    "ZBTJ": 20,
    "ZBYN": 15,
    "ZGBH": 15,
    "ZGGG": 15,
    "ZGHA": 15,
    "ZGHY": 15,
    "ZGNN": 10,
    "ZGOW": 15,
    "ZGSD": 15,
    "ZGSZ": 20,
    "ZHCC": 10,
    "ZHHH": 10,
    "ZJHK": 15,
    "ZJSY": 15,
    "ZLJQ": 15,
    "ZLLL": 15,
    "ZLXN": 15,
    "ZLXY": 20,
    "ZPLJ": 10,
    "ZPPP": 10,
    "ZSAM": 20,
    "ZSCG": 15,
    "ZSCN": 15,
    "ZSFZ": 15,
    "ZSHC": 20,
    "ZSJN": 15,
    "ZSLQ": 10,
    "ZSNB": 15,
    "ZSNJ": 15,
    "ZSOF": 15,
    "ZSPD": 20,
    "ZSQD": 15,
    "ZSQZ": 15,
    "ZSSS": 15,
    "ZSWZ": 10,
    "ZUCK": 15,
    "ZUDA": 5,
    "ZUGY": 15,
    "ZULS": 15,
    "ZUTF": 15,
    "ZUUU": 15,
    "ZWCM": 5,
    "ZWKL": 10,
    "ZWKN": 5,
    "ZWNL": 5,
    "ZWTN": 15,
    "ZWWW": 20,
    "ZYCC": 15,
    "ZYDU": 5,
    "ZYHB": 15,
    "ZYTL": 15,
    "ZYTX": 15,
    "ZYYJ": 15,
}
AIRPORT_ALIAS_TO_ICAO = {
    "奥什": "UCFO",
    "符拉迪沃斯托克": "UHWW",
    "海参崴": "UHWW",
    "胡占德": "UTDL",
    "苦盏": "UTDL",
    "素万那普": "VTBS",
    "曼谷": "VTBS",
    "清迈": "VTCC",
    "昆岛": "VVCS",
    "河内": "VVNB",
    "胡志明": "VVTS",
    "新山一": "VVTS",
    "大兴": "ZBAD",
    "北京大兴": "ZBAD",
    "呼和浩特": "ZBHH",
    "海拉尔": "ZBLA",
    "呼伦贝尔": "ZBLA",
    "石家庄": "ZBSJ",
    "天津": "ZBTJ",
    "太原": "ZBYN",
    "北海": "ZGBH",
    "广州": "ZGGG",
    "长沙": "ZGHA",
    "衡阳": "ZGHY",
    "南宁": "ZGNN",
    "揭阳": "ZGOW",
    "潮汕": "ZGOW",
    "珠海": "ZGSD",
    "深圳": "ZGSZ",
    "郑州": "ZHCC",
    "武汉": "ZHHH",
    "海口": "ZJHK",
    "三亚": "ZJSY",
    "嘉峪关": "ZLJQ",
    "兰州": "ZLLL",
    "西宁": "ZLXN",
    "西安": "ZLXY",
    "丽江": "ZPLJ",
    "昆明": "ZPPP",
    "厦门": "ZSAM",
    "常州": "ZSCG",
    "南昌": "ZSCN",
    "福州": "ZSFZ",
    "杭州": "ZSHC",
    "济南": "ZSJN",
    "台州": "ZSLQ",
    "宁波": "ZSNB",
    "南京": "ZSNJ",
    "合肥": "ZSOF",
    "浦东": "ZSPD",
    "上海浦东": "ZSPD",
    "青岛": "ZSQD",
    "泉州": "ZSQZ",
    "虹桥": "ZSSS",
    "上海虹桥": "ZSSS",
    "温州": "ZSWZ",
    "重庆": "ZUCK",
    "达州": "ZUDA",
    "贵阳": "ZUGY",
    "拉萨": "ZULS",
    "天府": "ZUTF",
    "成都天府": "ZUTF",
    "双流": "ZUUU",
    "成都双流": "ZUUU",
    "且末": "ZWCM",
    "库尔勒": "ZWKL",
    "布尔津": "ZWKN",
    "喀纳斯": "ZWKN",
    "新源": "ZWNL",
    "那拉提": "ZWNL",
    "和田": "ZWTN",
    "乌鲁木齐": "ZWWW",
    "长春": "ZYCC",
    "五大连池": "ZYDU",
    "哈尔滨": "ZYHB",
    "大连": "ZYTL",
    "沈阳": "ZYTX",
    "延吉": "ZYYJ",
}
FOREIGN_AIRPORT_ALIASES = {
    "奥什",
    "符拉迪沃斯托克",
    "海参崴",
    "胡占德",
    "苦盏",
    "素万那普",
    "曼谷",
    "清迈",
    "昆岛",
    "河内",
    "胡志明",
    "新山一",
    "图卢兹",
    "阿斯塔纳",
}
REQUIRED_INPUT_COLUMNS = sorted(
    set(
        BASE_COLUMNS[1:]
        + [
            "晚关舱门",
            "通知上客",
            "开始上客",
            "关客舱门",
            "关货舱门",
            "推出",
            "滑出",
            "滑入",
            "开客舱门",
            "取消",
            "备降",
        ]
    )
)
OUTPUT_BASE_COLUMNS = [
    "源行号",
    "航班日期",
    "航班号",
    "性质",
    "机型",
    "机号",
    "起飞站",
    "落地站",
] + TIME_NODE_COLUMNS + ["航班延误", "备注"]


@dataclass
class SheetData:
    name: str
    headers: list[str]
    rows: list[dict[str, Any]]
    datemode: int | None = None


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def as_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalize_header(value: Any) -> str:
    return as_text(value).replace("\n", "").replace("\r", "").strip()


def excel_serial_to_datetime(value: float, datemode: int) -> datetime:
    return xlrd.xldate.xldate_as_datetime(float(value), datemode)


def value_to_datetime(value: Any, datemode: int | None = None) -> datetime | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, time):
        return datetime.combine(datetime.today().date(), value)
    if isinstance(value, (int, float)):
        if datemode is not None:
            try:
                return excel_serial_to_datetime(float(value), datemode)
            except Exception:
                return None
        try:
            return datetime(1899, 12, 30) + timedelta(days=float(value))
        except Exception:
            return None
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%H:%M:%S", "%H:%M"):
            try:
                parsed = datetime.strptime(text, fmt)
                if fmt.startswith("%H"):
                    return datetime.combine(datetime.today().date(), parsed.time())
                return parsed
            except ValueError:
                continue
    return None


def display_value(value: Any, datemode: int | None = None) -> str:
    if isinstance(value, (int, float)) and datemode is not None:
        try:
            dt = excel_serial_to_datetime(float(value), datemode)
            if abs(float(value)) >= 1:
                return dt.strftime("%Y-%m-%d %H:%M")
            return dt.strftime("%H:%M")
        except Exception:
            pass
    return as_text(value)


def load_xls(path: Path) -> SheetData:
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        book = xlrd.open_workbook(str(path), formatting_info=False, logfile=io.StringIO())
    sheet = book.sheet_by_index(0)
    headers = [normalize_header(sheet.cell_value(0, col)) for col in range(sheet.ncols)]
    rows: list[dict[str, Any]] = []
    for row_index in range(1, sheet.nrows):
        record = {"源行号": row_index + 1}
        for col_index, header in enumerate(headers):
            if not header:
                continue
            record[header] = sheet.cell_value(row_index, col_index)
        rows.append(record)
    return SheetData(sheet.name, headers, rows, book.datemode)


def load_xlsx(path: Path) -> SheetData:
    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheet = workbook.worksheets[0]
    raw_headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
    headers = [normalize_header(value) for value in raw_headers]
    rows: list[dict[str, Any]] = []
    for row_index, values in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        record = {"源行号": row_index}
        for header, value in zip(headers, values):
            if header:
                record[header] = value
        rows.append(record)
    workbook.close()
    return SheetData(sheet.title, headers, rows, None)


def load_sheet(path: Path) -> SheetData:
    suffix = path.suffix.lower()
    if suffix == ".xls":
        return load_xls(path)
    if suffix in {".xlsx", ".xlsm"}:
        return load_xlsx(path)
    raise ValueError(f"不支持的文件格式：{path.suffix}。请使用 .xls 或 .xlsx 文件。")


def app_data_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


@lru_cache(maxsize=1)
def load_airport_taxi_minutes() -> dict[str, int]:
    taxi = dict(DEFAULT_TAXI_BY_ICAO)
    path = app_data_dir() / "机场滑行时间.xls"
    if not path.exists():
        return taxi
    try:
        book = xlrd.open_workbook(str(path), logfile=io.StringIO())
        sheet = book.sheet_by_index(0)
        for row_index in range(1, sheet.nrows):
            code = as_text(sheet.cell_value(row_index, 1)).upper()
            value = sheet.cell_value(row_index, 2)
            if len(code) == 4 and code.isalpha() and isinstance(value, (int, float)):
                taxi[code] = int(value)
    except Exception:
        return taxi
    return taxi


def airport_taxi_info(origin: str) -> tuple[str, int]:
    name = origin.strip()
    code = AIRPORT_ALIAS_TO_ICAO.get(name)
    taxi = load_airport_taxi_minutes()
    if code:
        return code, taxi.get(code, DEFAULT_DOMESTIC_TAXI_MINUTES)
    if name in FOREIGN_AIRPORT_ALIASES:
        return "境外机场", DEFAULT_FOREIGN_TAXI_MINUTES
    if len(name) == 4 and name.isascii() and name.isalpha():
        code = name.upper()
        return code, taxi.get(code, DEFAULT_FOREIGN_TAXI_MINUTES if not code.startswith("Z") else DEFAULT_DOMESTIC_TAXI_MINUTES)
    return "国内其他机场", DEFAULT_DOMESTIC_TAXI_MINUTES


def ensure_columns(sheet: SheetData, columns: Iterable[str]) -> None:
    missing = [column for column in columns if column not in sheet.headers and column != "源行号"]
    if missing:
        raise ValueError("源表缺少必要列：" + "、".join(missing))


def base_output(row: dict[str, Any], datemode: int | None) -> dict[str, str]:
    output: dict[str, str] = {}
    for column in OUTPUT_BASE_COLUMNS:
        if column == "源行号":
            output[column] = as_text(row.get(column))
        else:
            output[column] = display_value(row.get(column), datemode)
    return output


def should_skip_row(row: dict[str, Any]) -> bool:
    if as_text(row.get("性质")) in EXCLUDED_NATURES:
        return True
    if not is_blank(row.get("取消")):
        return True
    if not is_blank(row.get("备降")):
        return True
    return False


def report_date(row: dict[str, str]) -> str:
    date_text = as_text(row.get("航班日期"))
    if not date_text:
        return "X月X日"
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%Y/%m/%d %H:%M", "%Y/%m/%d"):
        try:
            parsed = datetime.strptime(date_text, fmt)
            return f"{parsed.month}月{parsed.day}日"
        except ValueError:
            continue
    return date_text.split()[0]


def report_flight(row: dict[str, str]) -> str:
    flight_no = as_text(row.get("航班号")) or "EUXXXX"
    origin = as_text(row.get("起飞站"))
    destination = as_text(row.get("落地站"))
    if origin or destination:
        return f"{flight_no}（{origin}-{destination}）"
    return flight_no


def should_include_in_report(row: dict[str, str]) -> bool:
    description = as_text(row.get("检查说明"))
    if description != "临界延误航班未备注协调过程":
        return True
    return is_blank(row.get("备注")) or as_text(row.get("输出备注")) == "无备注"


def report_key(row: dict[str, str]) -> str:
    return as_text(row.get("源行号")) or f"{as_text(row.get('航班日期'))}|{as_text(row.get('航班号'))}"


def build_report_lines(findings: dict[str, list[dict[str, str]]]) -> list[str]:
    lines: list[str] = []
    seen: set[tuple[str, str]] = set()
    for rows in findings.values():
        for row in rows:
            if not should_include_in_report(row):
                continue
            description = as_text(row.get("检查说明")) or "XXXXXXX"
            key = (report_key(row), description)
            if key in seen:
                continue
            seen.add(key)
            lines.append(f"{report_date(row)} {report_flight(row)} {description}，责任人 XXX")
    return lines


def build_visual_summary(findings: dict[str, list[dict[str, str]]]) -> list[dict[str, int | str]]:
    summary: list[dict[str, int | str]] = []
    for category, rows in findings.items():
        if category == "临界延误航班":
            count = len({report_key(row) for row in rows if should_include_in_report(row)})
        else:
            count = len(rows)
        summary.append({"category": category, "count": count})
    return summary


def build_findings(sheet: SheetData) -> dict[str, list[dict[str, str]]]:
    ensure_columns(sheet, REQUIRED_INPUT_COLUMNS)
    findings = {
        "晚关舱未录入原因": [],
        "始发关键时间缺失": [],
        "通用关键时间缺失": [],
        "临界延误航班": [],
    }

    for row in sheet.rows:
        if should_skip_row(row):
            continue

        late_close = as_text(row.get("晚关舱门"))
        if "***" in late_close:
            item = base_output(row, sheet.datemode)
            item.update({"问题字段": "晚关舱门", "检查说明": "晚关舱未录入"})
            findings["晚关舱未录入原因"].append(item)

        origin = as_text(row.get("起飞站"))
        if origin in {"天府", "双流"}:
            missing = [column for column in REQUIRED_ORIGIN_COLUMNS if is_blank(row.get(column))]
            if missing:
                item = base_output(row, sheet.datemode)
                missing_text = "、".join(missing)
                item.update({"问题字段": missing_text, "检查说明": f"{origin}{missing_text}时间未录入"})
                findings["始发关键时间缺失"].append(item)

        missing_all = [column for column in REQUIRED_ALL_COLUMNS if is_blank(row.get(column))]
        if missing_all:
            item = base_output(row, sheet.datemode)
            missing_text = "、".join(missing_all)
            item.update({"问题字段": missing_text, "检查说明": f"{missing_text}未录入"})
            findings["通用关键时间缺失"].append(item)

        delay_flag = as_text(row.get("航班延误"))
        if "延误" in delay_flag:
            remark = as_text(row.get("备注")) or "无备注"
            actual = value_to_datetime(row.get("实达"), sheet.datemode)
            scheduled = value_to_datetime(row.get("计达"), sheet.datemode)
            if actual and scheduled:
                diff_minutes = round((actual - scheduled).total_seconds() / 60, 1)
                if diff_minutes <= 30:
                    item = base_output(row, sheet.datemode)
                    item.update(
                        {
                            "临界类型": "落地临界延误",
                            "问题字段": "航班延误、实达、计达、备注",
                            "实达-计达(分钟)": str(diff_minutes).rstrip("0").rstrip("."),
                            "输出备注": remark,
                            "检查说明": "临界延误航班未备注协调过程",
                        }
                    )
                    findings["临界延误航班"].append(item)
            dep_actual = value_to_datetime(row.get("实飞"), sheet.datemode)
            dep_scheduled = value_to_datetime(row.get("计飞"), sheet.datemode)
            if dep_actual and dep_scheduled:
                airport_code, taxi_minutes = airport_taxi_info(as_text(row.get("起飞站")))
                dep_diff_minutes = round((dep_actual - dep_scheduled).total_seconds() / 60 - taxi_minutes, 1)
                if dep_diff_minutes <= 10:
                    item = base_output(row, sheet.datemode)
                    item.update(
                        {
                            "临界类型": "起飞临界延误",
                            "问题字段": "航班延误、实飞、计飞、起飞站、备注",
                            "起飞机场四字码": airport_code,
                            "起飞机场滑行时间(分钟)": str(taxi_minutes),
                            "起飞临界差值(分钟)": str(dep_diff_minutes).rstrip("0").rstrip("."),
                            "输出备注": remark,
                            "检查说明": "临界延误航班未备注协调过程",
                        }
                    )
                    findings["临界延误航班"].append(item)

    return findings


def write_output(findings: dict[str, list[dict[str, str]]], output_path: Path) -> None:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "汇总"
    summary.append(["分类", "数量"])
    for category, rows in findings.items():
        summary.append([category, len(rows)])
    summary.append(["合计", sum(len(rows) for rows in findings.values())])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = header_font
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 12

    visual = workbook.create_sheet("可视化")
    visual.append(["IOPS系统时间节点维护问题", "数量"])
    visual_summary = build_visual_summary(findings)
    for item in visual_summary:
        visual.append([item["category"], item["count"]])
    for cell in visual[1]:
        cell.fill = header_fill
        cell.font = header_font
    visual.column_dimensions["A"].width = 26
    visual.column_dimensions["B"].width = 12
    pie = PieChart()
    pie.title = "IOPS系统时间节点维护问题"
    data = Reference(visual, min_col=2, min_row=1, max_row=len(visual_summary) + 1)
    labels = Reference(visual, min_col=1, min_row=2, max_row=len(visual_summary) + 1)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.height = 8
    pie.width = 10
    visual.add_chart(pie, "D2")

    report = workbook.create_sheet("督查报告")
    report.append(["督查报告"])
    report_lines = build_report_lines(findings)
    if report_lines:
        for line in report_lines:
            report.append([line])
    else:
        report.append(["无问题航班"])
    for cell in report[1]:
        cell.fill = header_fill
        cell.font = header_font
    report.column_dimensions["A"].width = 90
    report.freeze_panes = "A2"

    for category, rows in findings.items():
        worksheet = workbook.create_sheet(category[:31])
        columns = OUTPUT_BASE_COLUMNS + ["问题字段"]
        if category == "临界延误航班":
            columns += [
                "临界类型",
                "实达-计达(分钟)",
                "起飞机场四字码",
                "起飞机场滑行时间(分钟)",
                "起飞临界差值(分钟)",
                "输出备注",
            ]
        columns += ["检查说明"]
        worksheet.append(columns)
        for row in rows:
            worksheet.append([row.get(column, "") for column in columns])
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for col_index, column in enumerate(columns, start=1):
            max_len = len(column)
            for cell in worksheet[get_column_letter(col_index)]:
                max_len = max(max_len, len(as_text(cell.value)))
            worksheet.column_dimensions[get_column_letter(col_index)].width = min(max(max_len + 2, 10), 36)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def default_output_path(input_path: Path) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return input_path.with_name(f"{input_path.stem}_督查结果_{timestamp}.xlsx")


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="航班动态维护情况自动督查工具")
    parser.add_argument("input", help="待检查的航班动态 Excel 文件，支持 .xls/.xlsx")
    parser.add_argument("-o", "--output", help="输出结果 Excel 路径，默认生成在源文件同目录")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    input_path = Path(args.input).expanduser().resolve()
    if not input_path.exists():
        print(f"找不到输入文件：{input_path}", file=sys.stderr)
        return 2
    output_path = Path(args.output).expanduser().resolve() if args.output else default_output_path(input_path)

    try:
        sheet = load_sheet(input_path)
        findings = build_findings(sheet)
        write_output(findings, output_path)
    except Exception as exc:
        print(f"检查失败：{exc}", file=sys.stderr)
        return 1

    print(f"已生成：{output_path}")
    for category, rows in findings.items():
        print(f"{category}: {len(rows)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
