"""Batch processing of TQ Analyst peak-area exports and a temperature program."""
from __future__ import annotations

import argparse
import ast
import json
import math
import operator
import re
import shutil
import sys
import tempfile
from bisect import bisect_left
from copy import copy
from dataclasses import dataclass
from datetime import datetime, time, timedelta
from itertools import pairwise
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.utils.cell import column_index_from_string

ROOT = Path(__file__).resolve().parents[1]
PROCESSED = "TQ_merged_output_processed.xlsx"
RESULT = "转化率_all.xlsx"
GASES = ("NH3", "NO", "N2O", "NO2")
MONTH = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
TITLE_TIME = re.compile(r"^\w{3}\s+([A-Za-z]{3})\s+(\d+)\s+(\d\d:\d\d:\d\d)\s+(\d{4})\b")


def number(value, context):
    if isinstance(value, bool) or value in (None, ""):
        raise ValueError(f"{context} 缺少有效数字")
    try:
        result = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{context} 无法读取数值 {value!r}") from exc
    if not math.isfinite(result):
        raise ValueError(f"{context} 需要有限数值")
    return result


def read_calibration(path):
    """Use only calibration fields, even when given a legacy settings file."""
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("标定文件须为 JSON 对象，格式见 assets/calibration.example.json")
    version = data.get("calibration_version")
    if not isinstance(version, str) or not version.strip():
        raise ValueError("请填写标定版本 calibration_version，不能使用空白示例运行")
    coefficients = data.get("calibration")
    if not isinstance(coefficients, dict):
        raise ValueError("标定文件缺少 calibration 对象")
    validated = {}
    for gas in GASES:
        pair = coefficients.get(gas)
        if (not isinstance(pair, list) or len(pair) != 2
                or any(type(v) not in (int, float) or not math.isfinite(v) for v in pair)
                or pair == [0, 0]):
            raise ValueError(f"{gas} 需要两个有限的标定系数 [a, b]，且不能同时为零")
        validated[gas] = pair
    return version.strip(), validated


def append_input(ws, values):
    """Preserve imported text, including labels beginning with an equals sign."""
    ws.append(values)
    for col, value in enumerate(values, 1):
        if isinstance(value, str) and value.startswith("="):
            ws.cell(ws.max_row, col).data_type = "s"


def program_inputs(batch, args, cfg):
    files = [p for p in batch.iterdir() if p.is_file() and
             p.suffix.lower() == ".xlsx" and p.stem.casefold().startswith("temperature-program")]
    if args.program:
        path = (batch / args.program).resolve()
    elif len(files) == 1:
        path = files[0]
    else:
        raise ValueError("需要一份 temperature-program*.xlsx，或用 --program 指定温程表文件名")
    wb = load_workbook(path, data_only=True)
    try:
        first = cfg["first_row"]
        if args.sheet:
            sheets = [wb[args.sheet]]
        else:
            sheets = [s for s in wb if s[f"{cfg['sample']}{first}"].value
                      and s[f"{cfg['temperature']}{first}"].value is not None
                      and s[f"{cfg['start']}{first}"].value is not None]
        if len(sheets) != 1:
            raise ValueError("请用 --sheet 指定本批次的温程工作表")
        ws = sheets[0]

        def val(field, row):
            return ws[f"{cfg[field]}{row}"].value

        stages = []
        for row in range(first, ws.max_row + 1):
            if val("temperature", row) is None:
                break
            temp, ramp, hold = (number(val(k, row), f"{ws.title}!{cfg[k]}{row}")
                                for k in ("temperature", "ramp", "hold"))
            if min(ramp, hold) < 0 or ramp + hold <= 0:
                raise ValueError(f"温程表第 {row} 行阶段时长有误")
            stages.append((temp, ramp + hold))
        samples = []
        for row in range(first, ws.max_row + 1):
            name = val("sample", row)
            if name is None:
                break
            clock = val("start", row)
            if isinstance(clock, (int, float)) and 0 <= clock < 1:
                clock = (datetime.min + timedelta(seconds=round(clock * 86400))).time()
            if isinstance(clock, str):
                clock = time.fromisoformat(clock.strip())
            if not isinstance(clock, (time, datetime)):
                raise ValueError(f"{name} 的启动时间无效（温程表第 {row} 行）")
            samples.append((str(name).strip(), clock))
        if not stages or not samples or len({n for n, _ in samples}) != len(samples):
            raise ValueError("温程表的温度段或样品名单为空，或存在重复样品名")
        return stages, samples
    finally:
        wb.close()


def resolve_sources(batch, samples, aliases):
    files = [p for p in batch.iterdir() if p.is_file() and p.suffix.lower() in
             (".xlsx", ".xls") and not p.name.startswith("~$")]
    matched = []
    for name, clock in samples:
        if name in aliases:
            choices = [p for p in files if p.name.casefold() == aliases[name].casefold()]
        else:
            short = name.split("/", 1)[0].strip()
            choices = [p for p in files if p.stem.casefold() == name.casefold()]
            if not choices:
                choices = [p for p in files if p.stem.casefold() == short.casefold()]
        if len(choices) != 1:
            raise ValueError(f"{name} 匹配到 {len(choices)} 个输入表，请用 --sample-file '样品名=文件名'")
        matched.append((name, clock, choices[0]))
    if len({p for _, _, p in matched}) != len(matched):
        raise ValueError("温程表中多个样品匹配到同一个峰面积文件")
    return matched


def raw_rows(path):
    if path.suffix.lower() == ".xls":
        import xlrd
        book = xlrd.open_workbook(path)
        try:
            sheet = book.sheet_by_index(0)
            rows = []
            for i in range(sheet.nrows):
                values = sheet.row_values(i)
                if values and sheet.cell_type(i, 0) == xlrd.XL_CELL_DATE:
                    values[0] = xlrd.xldate_as_datetime(values[0], book.datemode)
                for j in range(2, min(6, len(values))):
                    if sheet.cell_type(i, j) == xlrd.XL_CELL_ERROR:
                        raise ValueError(f"{path.name}!{get_column_letter(j + 1)}{i + 1} 为错误值")
                rows.append(tuple(None if v == "" else v for v in values))
            return rows
        finally:
            book.release_resources()
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(book.worksheets[0].values)
    finally:
        book.close()


def timestamp(title):
    if isinstance(title, datetime):
        return title
    match = TITLE_TIME.match(str(title).strip())
    if not match:
        raise ValueError(f"无法读取谱图采集开始时间 {title!r}")
    month, day, clock, year = match.groups()
    return datetime.combine(datetime(int(year), MONTH.index(month.title()) + 1, int(day)),
                            time.fromisoformat(clock))


@dataclass
class Spectrum:
    row: int
    start: datetime | None
    ppm: tuple
    bypass: bool


def processed_sheet(wb, tab, path, cfg, cache):
    rows = raw_rows(path)
    headers = [re.sub(r"\s+", "", str(h)).casefold() for h in rows[5][2:6]] if len(rows) > 5 else []
    if headers != [g.lower() + "area" for g in GASES]:
        raise ValueError(f"{path.name} 第一页第 6 行 C–F 的峰面积表头不匹配")
    ws = wb.create_sheet(tab)
    points = []
    for r, values in enumerate(rows, 1):
        # TQ export columns A:G include the original spectrum title, file and SO2.
        append_input(ws, values[:7])
        if r < 8:
            continue
        areas = values[2:6]
        if not any(v not in (None, "") for v in areas):
            break
        ppm = []
        for j, gas in enumerate(GASES):
            source = ws.cell(r, j + 3)
            area = number(source.value, f"{path.name}!{source.coordinate}")
            source.value = area
            a, b = cfg["calibration"][gas]
            value = a * area**2 + b * area
            if not math.isfinite(value):
                raise ValueError(f"{path.name}!{source.coordinate} 标定结果超出数值范围")
            cell = ws.cell(r, j + 8, f"={a}*{source.coordinate}^2+{b}*{source.coordinate}")
            cache[cell.coordinate] = value
            ppm.append(value)
        title = values[0]
        mark = "bypass" in str(title).casefold()
        dt = None if mark and not TITLE_TIME.match(str(title).strip()) else timestamp(title)
        points.append(Spectrum(r, dt, tuple(ppm), mark))
    for col, label in enumerate([g + " ppm" for g in GASES] + ["温度/°C"], 8):
        ws.cell(6, col, label).font = Font(bold=True, color="426C9B")
    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 44
    for c in "CDEFGHIJKL":
        ws.column_dimensions[c].width = 15
    ws.freeze_panes = "C8"
    return points


def selections(points, clock, stages):
    marks = [i for i, p in enumerate(points) if p.bypass]
    if len(marks) != 1 or marks[0] < 2:
        raise ValueError("需要一个 bypass 标记，且标记前至少有两张谱")
    idx = marks[0]
    yield "bypass", None, points[idx-2:idx+1]
    dated = [p for p in points if p.start is not None]
    stamps = [p.start for p in dated]
    if not stamps or any(a >= b for a, b in pairwise(stamps)):
        raise ValueError("谱图时间戳为空或顺序异常")
    start = clock
    if isinstance(clock, time):
        start = datetime.combine(stamps[0].date(), clock)
        if start < stamps[0]:
            start += timedelta(days=1)
    for temp, minutes in stages:
        end = start + timedelta(minutes=minutes)
        # A spectrum is complete when the next acquisition has begun by the endpoint.
        i = bisect_left(stamps, end)
        boundary = i if i < len(stamps) and stamps[i] == end else i - 1
        picked = dated[max(0, boundary-3):boundary]
        if len(picked) != 3 or picked[0].start < start or any(p.bypass for p in picked):
            raise ValueError(f"{temp:g} °C 在本段内无法定位三张完整谱")
        yield temp, end, picked
        start = end

# Evaluate the template's arithmetic once, using the exact same translated expression
# that is saved to Excel. Only references, constants and arithmetic operators occur.
OPS = {ast.Add:operator.add, ast.Sub:operator.sub, ast.Mult:operator.mul,
       ast.Div:operator.truediv, ast.UAdd:operator.pos, ast.USub:operator.neg}


def arithmetic(expr, values):
    def visit(node):
        if isinstance(node, ast.Name):
            return values[node.id]
        if isinstance(node, ast.Constant) and type(node.value) in (int, float):
            return node.value
        if isinstance(node, ast.BinOp) and type(node.op) in OPS:
            return OPS[type(node.op)](visit(node.left), visit(node.right))
        if isinstance(node, ast.UnaryOp) and type(node.op) in OPS:
            return OPS[type(node.op)](visit(node.operand))
        raise ValueError(f"模板包含未支持的算式 {expr}")
    return visit(ast.parse(expr.replace("$", ""), mode="eval").body)


def styled_cell(ws, proto, row, col, example_row, value):
    target = ws.cell(row, col)
    target._style = copy(proto.cell(example_row, col)._style)
    target.value = value
    return target


def result_sheet(ws, proto, groups, cache, trace, sample):
    for k, (stage, end, selected) in enumerate(groups):
        first, calc = 2 + 4*k, 3 + k
        for i in range(4):
            example = (2 if k == 0 else 6) + i
            row = first + i
            ws.row_dimensions[row].height = proto.row_dimensions[example].height
            label = stage if i == 0 else ("ave" if i == 3 else None)
            styled_cell(ws, proto, row, 1, example, label)
            for j, letter in enumerate("BCDE"):
                if i < 3:
                    value = selected[i].ppm[j]
                else:
                    value = f"=AVERAGE({letter}{first}:{letter}{first+2})"
                    cache[f"{letter}{row}"] = sum(p.ppm[j] for p in selected) / 3
                styled_cell(ws, proto, row, j+2, example, value)
        model_row = 3 if not k else 4
        styled_cell(ws, proto, calc, 7, model_row, stage if k else "BYPASS")
        for dest, src in zip("HIJK", "BCDE"):
            ref = f"{src}{first+3}"
            cell = styled_cell(ws, proto, calc, column_index_from_string(dest), model_row, "="+ref)
            cache[cell.coordinate] = cache[ref]
        if k:
            for col in range(12, 23):
                orig = proto.cell(4, col)
                address = f"{orig.column_letter}{calc}"
                formula = Translator(orig.value, origin=orig.coordinate).translate_formula(address)
                try:
                    cached = arithmetic(formula[1:], cache)
                except ZeroDivisionError:
                    cached = ""
                cache[address] = cached
                if col >= 17:
                    formula = f'=IFERROR({formula[1:]},"")'
                styled_cell(ws, proto, calc, col, 4, formula)
        append_input(trace, [sample, ws.title, stage, end, *[p.row for p in selected],
                             *[p.start for p in selected]])


def heading(ws, row, labels):
    for col, label in enumerate(labels, 1):
        cell = ws.cell(row, col, label)
        cell.data_type = "s"
        cell.font = Font(name="等线", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="34546D")


def summary_sheet(ws, reaction, cfg, stages, samples, caches):
    metrics = cfg["reactions"][reaction]
    for block, metric in enumerate(metrics):
        first = 1 + block * (len(stages) + 3)
        heading(ws, first, [reaction + "｜" + cfg["metrics"][metric]])
        ws.merge_cells(start_row=first, start_column=1, end_row=first, end_column=len(samples)+1)
        heading(ws, first+1, ["温度/°C"] + [name for name, _ in samples])
        for i, (temp, _) in enumerate(stages):
            row = first + 2 + i
            ws.cell(row, 1, temp)
            for col, (_, tab) in enumerate(samples, 2):
                addr = metric.lstrip("-") + str(i + 4)
                ref = quote_sheetname(tab) + "!" + addr
                sign = "-" if metric.startswith("-") else ""
                out = ws.cell(row, col, f'=IF(ISNUMBER({ref}),{sign}{ref},"")')
                value = caches[tab][addr]
                caches[ws.title][out.coordinate] = -value if sign and value != "" else value
                out.number_format = "0.000"
    ws.column_dimensions["A"].width = 15
    for c, (name, _) in enumerate(samples, 2):
        ws.column_dimensions[get_column_letter(c)].width = max(18, min(50, len(name)*2+2))
    ws.freeze_panes = "B3"


def save_cached(book, caches, path):
    """Fill the OOXML cached value of each formula after openpyxl has written it."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    raw = path.with_suffix(".draft")
    book.save(raw)
    parts = {f"xl/worksheets/sheet{i}.xml": caches.get(s.title, {})
             for i, s in enumerate(book.worksheets, 1)}
    with ZipFile(raw) as src, ZipFile(path, "w") as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename in parts:
                values = parts[info.filename]
                xml = ET.fromstring(data)
                for cell in xml.iter(ns+"c"):
                    if cell.find(ns+"f") is None:
                        continue
                    value = values[cell.attrib["r"]]
                    node = cell.find(ns+"v")
                    if node is None:
                        node = ET.SubElement(cell, ns+"v")
                    if value == "":
                        cell.set("t", "str")
                        node.text = None
                    else:
                        node.text = repr(value)
                data = ET.tostring(xml, encoding="utf-8", xml_declaration=True)
            dst.writestr(info, data)
    raw.unlink()


def sheet_name(stem, used):
    base = re.sub(r"[\[\]:*?/\\]", "_", stem).strip("'") or "样品"
    name = base[:31].rstrip("'")
    i = 1
    while name.casefold() in used:
        suffix = f"_{i}"
        name = base[:31-len(suffix)] + suffix
        i += 1
    used.add(name.casefold())
    return name


def publish(staging, parent):
    # Each completed run gets its own directory, including concurrent runs.
    i = 1
    while True:
        dest = parent / ("处理结果" if i == 1 else f"处理结果_{i:03d}")
        if not dest.exists():
            try:
                staging.rename(dest)
                return dest
            except OSError:
                if not dest.exists():
                    raise
        i += 1


def run(args):
    batch = args.batch.resolve(strict=True)
    if not batch.is_dir():
        raise ValueError("请提供包含温程表和 TQ 导出文件的批次目录")
    cfg = json.loads((ROOT / "process-tq-activity-settings.json").read_text(encoding="utf-8-sig"))
    reaction = args.reaction.upper().replace(" ", "").replace("₃", "3")
    reaction = {"NH3-OXIDATION": "NH3氧化", "NO-OXIDATION": "NO氧化"}.get(reaction, reaction)
    if reaction not in cfg["reactions"]:
        raise ValueError("反应类型可选 " + "、".join(cfg["reactions"]))
    cfg["calibration_version"], cfg["calibration"] = read_calibration(args.calibration)
    stages, samples = program_inputs(batch, args, cfg["program"])
    aliases = {}
    for pair in args.sample_file:
        name, sep, filename = pair.partition("=")
        if not sep or name not in dict(samples) or name in aliases:
            raise ValueError(f"样品映射无效 {pair}")
        aliases[name] = filename
    sources = resolve_sources(batch, samples, aliases)
    raw_book = Workbook()
    raw_book.remove(raw_book.active)
    result = load_workbook(ROOT / "assets" / "conversion.xlsx")
    proto = result["sheet1"]
    summary = result.create_sheet("汇总")
    trace = result.create_sheet("取谱记录")
    append_input(trace, ["取谱来源", PROCESSED, "标定版本", cfg["calibration_version"]])
    heading(trace, 2, ["样品", "源工作表", "阶段/°C", "程序段结束时刻",
                       "行号1", "行号2", "行号3", "采集开始1", "采集开始2", "采集开始3"])
    raw_cache, calc_cache = {}, {summary.title: {}}
    used = {s.casefold() for s in result.sheetnames} | {"history"}
    tabs = []
    for name, clock, path in sources:
        tab = sheet_name(path.stem, used)
        raw_cache[tab], calc_cache[tab] = {}, {}
        pts = processed_sheet(raw_book, tab, path, cfg, raw_cache[tab])
        ws = result.copy_worksheet(proto)
        ws.title = tab
        try:
            result_sheet(ws, proto, selections(pts, clock, stages), calc_cache[tab], trace, name)
        except ValueError as exc:
            raise ValueError(f"{name}: {exc}") from exc
        tabs.append((name, tab))
    result.remove(proto)
    summary_sheet(summary, reaction, cfg, stages, tabs, calc_cache)
    for row in trace.iter_rows(min_row=3):
        for col in (3, 7, 8, 9):
            row[col].number_format = "yyyy-mm-dd hh:mm:ss"
    for col, width in zip("ABCDEFGHIJ", (24, 40, 18, 24, 10, 10, 10, 24, 24, 24)):
        trace.column_dimensions[col].width = width
    trace.auto_filter.ref = f"A2:J{trace.max_row}"
    trace.freeze_panes = "D3"
    parent = args.output_parent.resolve() if args.output_parent else batch
    parent.mkdir(parents=True, exist_ok=True)
    staging = Path(tempfile.mkdtemp(prefix=".tq-", dir=parent))
    try:
        save_cached(raw_book, raw_cache, staging / PROCESSED)
        save_cached(result, calc_cache, staging / RESULT)
        dest = publish(staging, parent)
    finally:
        if staging.exists():
            shutil.rmtree(staging)
        result.close()
        raw_book.close()
    print(f"{reaction}，{len(tabs)} 个样品，{len(stages)} 个温度段")
    for file in (PROCESSED, RESULT):
        print(dest / file)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("batch", type=Path, help="单套温程的批次文件夹")
    parser.add_argument("--reaction", required=True,
                        help="SSCR、FSCR、NH3氧化 (NH3-oxidation)、NO氧化 (NO-oxidation)")
    parser.add_argument("--calibration", required=True, type=Path, metavar="FILE",
                        help="本地标定 JSON，格式见 assets/calibration.example.json")
    parser.add_argument("--program", help="指定温程表文件名或绝对路径")
    parser.add_argument("--sheet", help="指定温程表中的工作表名")
    parser.add_argument("--sample-file", action="append", default=[], metavar="样品=文件名")
    parser.add_argument("--output-parent", type=Path, help="结果目录的父目录，默认批次目录")
    args = parser.parse_args()
    try:
        run(args)
    except (ValueError, OSError, KeyError, ImportError, BadZipFile, InvalidFileException,
            OverflowError) as exc:
        parser.exit(1, f"处理未完成：{exc}\n")


if __name__ == "__main__":
    main()
