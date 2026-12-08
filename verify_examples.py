import argparse
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from csv_keep import decoding_options, read_csv, save_xlsx


EXAMPLES = Path(__file__).resolve().parent / "examples"
NAMESPACE = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def verify_xlsx(path):
    with ZipFile(path) as archive:
        sheet = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    cells = {cell.get("r"): cell for cell in sheet.findall(".//s:c", NAMESPACE)}
    expected = {
        "A2": ("inlineStr", "한글"),
        "B2": ("inlineStr", "00123"),
        "B3": ("inlineStr", "12345"),
        "C2": ("inlineStr", "12345678901234567890"),
        "D2": ("n", "42"),
        "D3": ("n", "-7"),
        "D5": ("inlineStr", "007"),
        "E2": ("inlineStr", "쉼표, 유지"),
        "E3": ("inlineStr", '첫 줄\n둘째 "줄"'),
        "E4": ("inlineStr", "=1+1"),
        "E5": ("inlineStr", "+2+3"),
        "F5": ("inlineStr", "#N/A"),
    }
    for address, (expected_kind, expected_text) in expected.items():
        cell = cells[address]
        kind = cell.get("t")
        text = cell.findtext("s:is/s:t", namespaces=NAMESPACE)
        if kind == "n":
            text = cell.findtext("s:v", namespaces=NAMESPACE)
        if (kind, text) != (expected_kind, expected_text):
            raise ValueError(f"{path.name} {address}: {(kind, text)!r} != {(expected_kind, expected_text)!r}")
    if "".join(cells["F2"].itertext()) or sheet.findall(".//s:f", NAMESPACE):
        raise ValueError(f"{path.name}: expected a blank F2 and no formula elements")


def main():
    parser = argparse.ArgumentParser(description="합성 XLSX 샘플의 셀 유형과 값을 XML로 확인합니다.")
    parser.add_argument("--regenerate", action="store_true", help="CSV에서 XLSX 샘플을 다시 저장합니다.")
    args = parser.parse_args()
    for name, encoding in (("utf8", "UTF-8"), ("cp949", "CP949")):
        source = EXAMPLES / f"{name}.csv"
        destination = EXAMPLES / "excel-check" / f"{name}.xlsx"
        data = source.read_bytes()
        if decoding_options(data)[0] != encoding:
            raise ValueError(f"{source.name}: unexpected automatic encoding")
        if args.regenerate:
            destination.parent.mkdir(exist_ok=True)
            save_xlsx(read_csv(data, encoding), {2, 3}, source, destination)
        verify_xlsx(destination)
        print(f"{destination.relative_to(EXAMPLES.parent)}: XML 검증 통과")


if __name__ == "__main__":
    main()
