from __future__ import annotations

import re
import shutil
import sys
import tempfile
import os
from collections import Counter
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo
from xml.etree import ElementTree as ET

from openpyxl import load_workbook


TARGET_HEADERS = {"BEGINTIME", "STOPTIME", "addTime"}
DATE_FORMAT = "yyyy-mm-dd hh:mm:ss.000"
OUTPUT_SUFFIX = "_时间显示已统一"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS = f"{{{MAIN_NS}}}"


def column_letter(number: int) -> str:
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def find_inputs() -> list[Path]:
    supplied = [Path(item).resolve() for item in sys.argv[1:]]
    if supplied:
        return supplied
    download_dir = Path(__file__).resolve().parent.parent
    return sorted(
        path
        for path in download_dir.glob("Results-*.xlsx")
        if OUTPUT_SUFFIX not in path.stem and not path.name.startswith("~$")
    )


def detect_target_columns(path: Path) -> tuple[list[int], list[str]]:
    workbook = load_workbook(path, read_only=True, data_only=False)
    if len(workbook.sheetnames) != 1:
        workbook.close()
        raise ValueError("当前脚本要求每个文件只有一个工作表")
    worksheet = workbook[workbook.sheetnames[0]]
    headers = [cell.value for cell in next(worksheet.iter_rows(min_row=1, max_row=1))]
    workbook.close()
    pairs = [
        (index + 1, str(value).strip())
        for index, value in enumerate(headers)
        if str(value).strip() in TARGET_HEADERS
    ]
    if not pairs:
        raise ValueError("未找到 BEGINTIME、STOPTIME 或 addTime 列")
    return [item[0] for item in pairs], [item[1] for item in pairs]


def collect_numeric_style_ids(path: Path, target_columns: list[int]) -> tuple[set[int], Counter]:
    target_letters = {column_letter(number) for number in target_columns}
    style_ids: set[int] = set()
    counts: Counter = Counter()
    cell_pattern = re.compile(r"([A-Z]+)\d+")
    with ZipFile(path) as archive, archive.open("xl/worksheets/sheet1.xml") as stream:
        for event, element in ET.iterparse(stream, events=("end",)):
            if element.tag == NS + "c":
                match = cell_pattern.fullmatch(element.attrib.get("r", ""))
                if match and match.group(1) in target_letters:
                    cell_type = element.attrib.get("t")
                    style_id = int(element.attrib.get("s", "0"))
                    if cell_type not in {"s", "str", "inlineStr"} and element.find(NS + "v") is not None:
                        if style_id == 0:
                            raise ValueError(f"{element.attrib.get('r')} 使用通用样式，无法安全地只修改时间列")
                        style_ids.add(style_id)
                        counts[match.group(1)] += 1
            element.clear()
    if not style_ids:
        raise ValueError("时间列中未找到数值型日期时间")
    return style_ids, counts


def updated_styles_xml(source: bytes, target_style_ids: set[int]) -> bytes:
    namespaces = []
    for _, item in ET.iterparse(__import__("io").BytesIO(source), events=("start-ns",)):
        if item not in namespaces:
            namespaces.append(item)
    for prefix, uri in namespaces:
        ET.register_namespace(prefix or "", uri)

    root = ET.fromstring(source)
    num_fmts = root.find(NS + "numFmts")
    if num_fmts is None:
        num_fmts = ET.Element(NS + "numFmts", {"count": "0"})
        insert_at = next((i for i, child in enumerate(root) if child.tag == NS + "fonts"), 0)
        root.insert(insert_at, num_fmts)

    desired_id = None
    used_ids = set()
    for item in num_fmts.findall(NS + "numFmt"):
        number_id = int(item.attrib["numFmtId"])
        used_ids.add(number_id)
        if item.attrib.get("formatCode") == DATE_FORMAT:
            desired_id = number_id
    if desired_id is None:
        desired_id = max({163, *used_ids}) + 1
        ET.SubElement(num_fmts, NS + "numFmt", {"numFmtId": str(desired_id), "formatCode": DATE_FORMAT})
    num_fmts.set("count", str(len(num_fmts.findall(NS + "numFmt"))))

    cell_xfs = root.find(NS + "cellXfs")
    if cell_xfs is None:
        raise ValueError("styles.xml 缺少 cellXfs")
    styles = cell_xfs.findall(NS + "xf")
    for style_id in target_style_ids:
        if style_id >= len(styles):
            raise ValueError(f"无效样式编号：{style_id}")
        styles[style_id].set("numFmtId", str(desired_id))
        styles[style_id].set("applyNumberFormat", "1")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def widen_columns_prefix(prefix: bytes, target_columns: list[int]) -> bytes:
    start = prefix.find(b"<cols")
    end = prefix.find(b"</cols>")
    if start < 0 or end < 0:
        return prefix
    end += len(b"</cols>")
    block = prefix[start:end]
    root = ET.fromstring(block)
    for number in target_columns:
        exact = None
        for item in root.findall("col"):
            if item.attrib.get("min") == str(number) and item.attrib.get("max") == str(number):
                exact = item
                break
        if exact is None:
            exact = ET.SubElement(root, "col", {"min": str(number), "max": str(number)})
        current = float(exact.attrib.get("width", "0"))
        exact.set("width", str(max(current, 25.0)))
        exact.set("customWidth", "1")
    new_block = ET.tostring(root, encoding="utf-8", short_empty_elements=True)
    return prefix[:start] + new_block + prefix[end:]


def copy_zip_with_changes(source: Path, destination: Path, styles_xml: bytes, target_columns: list[int]) -> None:
    with ZipFile(source, "r") as input_zip, ZipFile(destination, "w", allowZip64=True) as output_zip:
        for info in input_zip.infolist():
            if info.filename == "xl/styles.xml":
                output_zip.writestr(info, styles_xml, compress_type=info.compress_type)
                continue
            if info.filename == "xl/worksheets/sheet1.xml":
                with input_zip.open(info) as source_stream, output_zip.open(info, "w", force_zip64=True) as target_stream:
                    prefix = source_stream.read(262144)
                    target_stream.write(widen_columns_prefix(prefix, target_columns))
                    shutil.copyfileobj(source_stream, target_stream, length=1024 * 1024)
                continue
            with input_zip.open(info) as source_stream, output_zip.open(info, "w", force_zip64=True) as target_stream:
                shutil.copyfileobj(source_stream, target_stream, length=1024 * 1024)


def verify(path: Path, target_headers: list[str]) -> None:
    with ZipFile(path) as archive:
        bad_member = archive.testzip()
        if bad_member:
            raise ValueError(f"ZIP 校验失败：{bad_member}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook[workbook.sheetnames[0]]
    headers = [cell.value for cell in next(worksheet.iter_rows(min_row=1, max_row=1))]
    index = {str(value).strip(): i for i, value in enumerate(headers)}
    checked = set()
    for row in worksheet.iter_rows(min_row=2):
        for header in target_headers:
            cell = row[index[header]]
            if cell.value is not None and not isinstance(cell.value, str):
                if cell.number_format != DATE_FORMAT:
                    raise ValueError(f"{cell.coordinate} 格式复核失败：{cell.number_format}")
                checked.add(header)
        if len(checked) == len(target_headers):
            break
    workbook.close()
    if checked != set(target_headers):
        raise ValueError(f"未能复核全部时间列：{sorted(set(target_headers) - checked)}")


def process(path: Path, output_dir: Path) -> Path:
    target_columns, target_headers = detect_target_columns(path)
    style_ids, counts = collect_numeric_style_ids(path, target_columns)
    with ZipFile(path) as archive:
        styles_xml = updated_styles_xml(archive.read("xl/styles.xml"), style_ids)

    output_dir.mkdir(parents=True, exist_ok=True)
    output = output_dir / f"{path.stem}{OUTPUT_SUFFIX}.xlsx"
    descriptor, temporary_name = tempfile.mkstemp(prefix="time_format_", suffix=".xlsx", dir=output_dir)
    os.close(descriptor)
    temporary = Path(temporary_name)
    try:
        copy_zip_with_changes(path, temporary, styles_xml, target_columns)
        verify(temporary, target_headers)
        temporary.replace(output)
    finally:
        if temporary.exists():
            temporary.unlink()
    print(f"[完成] {path.name}")
    print(f"  时间列：{', '.join(target_headers)}")
    print(f"  数值时间：{dict(counts)}")
    print(f"  输出：{output}")
    return output


def main() -> int:
    inputs = find_inputs()
    if not inputs:
        print("未找到 Results-*.xlsx", file=sys.stderr)
        return 1
    output_dir = Path(__file__).resolve().parent / "outputs" / "统一时间显示"
    print(f"将处理 {len(inputs)} 个文件；统一格式：{DATE_FORMAT}")
    for input_path in inputs:
        process(input_path, output_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
