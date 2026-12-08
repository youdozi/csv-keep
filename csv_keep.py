import codecs
import csv
import io
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook
from openpyxl.utils import get_column_letter


ENCODINGS = {
    "UTF-8": "utf-8",
    "UTF-8 BOM": "utf-8-sig",
    "CP949": "cp949",
}
INTEGER = re.compile(r"(?:0|-?[1-9][0-9]{0,14})")
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
MAX_ROWS = 1_048_576
MAX_COLUMNS = 16_384
MAX_CELL_LENGTH = 32_767


def decoding_options(data):
    if data.startswith(codecs.BOM_UTF8):
        data.decode("utf-8-sig")
        return ("UTF-8 BOM",)

    options = []
    for name in ("UTF-8", "CP949"):
        try:
            data.decode(ENCODINGS[name])
        except UnicodeDecodeError:
            continue
        options.append(name)
    if not options:
        raise ValueError("UTF-8 또는 CP949로 읽을 수 없는 바이트가 있습니다. 원본 인코딩을 확인하세요.")
    return tuple(options)


def read_csv(data, encoding):
    has_bom = data.startswith(codecs.BOM_UTF8)
    if encoding == "UTF-8 BOM" and not has_bom:
        raise ValueError("UTF-8 BOM 표시가 없습니다. UTF-8 또는 CP949를 선택하세요.")
    if encoding == "UTF-8" and has_bom:
        raise ValueError("파일 시작에 BOM이 있습니다. UTF-8 BOM을 선택하세요.")

    reader = csv.reader(io.StringIO(data.decode(ENCODINGS[encoding]), newline=""), strict=True)
    rows = []
    try:
        for row in reader:
            if not row:
                continue
            if len(row) > MAX_COLUMNS or len(rows) == MAX_ROWS:
                raise ValueError(f"CSV {reader.line_num}번째 줄이 XLSX의 행 또는 열 한도를 넘습니다.")
            if rows and len(row) != len(rows[0]):
                raise ValueError(
                    f"CSV {reader.line_num}번째 줄의 열이 {len(row):,}개입니다. "
                    f"첫 행과 같은 {len(rows[0]):,}개가 필요합니다."
                )
            for index, value in enumerate(row, start=1):
                if INVALID_XML.search(value) or len(value.encode("utf-16-le")) // 2 > MAX_CELL_LENGTH:
                    raise ValueError(
                        f"CSV {reader.line_num}번째 줄 {get_column_letter(index)}열에 "
                        "XLSX에 저장할 수 없는 문자 또는 너무 긴 값이 있습니다."
                    )
            rows.append(row)
    except csv.Error as error:
        raise ValueError(
            f"CSV {reader.line_num}번째 줄 부근을 읽을 수 없습니다. 따옴표와 필드 길이를 확인하세요."
        ) from error
    if not rows:
        raise ValueError("CSV에 읽을 행이 없습니다.")
    return rows


def save_xlsx(rows, text_columns, source, destination):
    source = Path(source)
    destination = Path(destination)
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("저장 파일의 확장자는 .xlsx여야 합니다.")
    if destination.resolve() == source.resolve() or (
        destination.exists() and source.exists() and destination.samefile(source)
    ):
        raise ValueError("원본과 다른 경로에 저장하세요.")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "CSV"
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            if not value:
                # Keep the cell address even when the final CSV row has only empty fields.
                sheet.cell(row_index, column_index).number_format = "@"
            elif row_index > 1 and column_index not in text_columns and INTEGER.fullmatch(value):
                sheet.cell(row_index, column_index, int(value))
            else:
                cell = sheet.cell(row_index, column_index, value.replace("\r\n", "\n").replace("\r", "\n"))
                cell.data_type = "s"

    with NamedTemporaryFile(dir=destination.parent, suffix=".xlsx", delete=False) as temporary:
        temporary_path = Path(temporary.name)
    try:
        workbook.save(temporary_path)
        os.replace(temporary_path, destination)
    finally:
        temporary_path.unlink(missing_ok=True)
        workbook.close()
