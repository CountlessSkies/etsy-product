"""Convert supported product CSV/XLSX exports into standalone HTML dashboards."""

from __future__ import annotations

import argparse
import base64
import csv
import gzip
import json
import re
import sys
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


ROOT = Path(__file__).resolve().parent


def embedded_template(encoded: str) -> str:
    return gzip.decompress(base64.b64decode(encoded)).decode("utf-8")

DASHBOARD_TEMPLATE_DATA = (
    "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"
)
GALLERY_TEMPLATE_DATA = (
    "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"
)

DASHBOARD_TEMPLATE = embedded_template(DASHBOARD_TEMPLATE_DATA)
DASHBOARD_TEMPLATE = DASHBOARD_TEMPLATE.replace(
    '<option value="seven_days_sales">Sort by: 7-Days Sales</option>',
    '<option value="seven_days_sales" selected>Sort by: 7-Days Sales</option>',
).replace(
    "document.getElementById('sort-select').value = 'total_sales';",
    "document.getElementById('sort-select').value = 'seven_days_sales';",
)
GALLERY_TEMPLATE = embedded_template(GALLERY_TEMPLATE_DATA)


def column_index(column: str) -> int:
    result = 0
    for character in column:
        result = result * 26 + ord(character) - ord("A") + 1
    return result - 1


def read_xlsx(path: Path) -> list[list[str]]:
    namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as archive:
        sheet = "xl/worksheets/sheet1.xml"
        if sheet not in archive.namelist():
            candidates = [name for name in archive.namelist() if name.startswith("xl/worksheets/") and name.endswith(".xml")]
            if not candidates:
                raise ValueError("No worksheet found in XLSX file.")
            sheet = candidates[0]

        strings: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            strings_root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in strings_root.findall(".//x:si", namespace):
                strings.append("".join(node.text or "" for node in item.findall(".//x:t", namespace)))

        sheet_root = ET.fromstring(archive.read(sheet))
        sparse_rows: list[dict[int, str]] = []
        width = 0
        for row in sheet_root.findall(".//x:row", namespace):
            values: dict[int, str] = {}
            for cell in row.findall("x:c", namespace):
                match = re.match(r"([A-Z]+)", cell.get("r", ""))
                if not match:
                    continue
                index = column_index(match.group(1))
                value_node = cell.find("x:v", namespace)
                inline_node = cell.find("x:is/x:t", namespace)
                if cell.get("t") == "s" and value_node is not None:
                    shared_index = int(value_node.text or 0)
                    value = strings[shared_index] if shared_index < len(strings) else ""
                elif inline_node is not None:
                    value = inline_node.text or ""
                else:
                    value = value_node.text if value_node is not None else ""
                values[index] = value or ""
            sparse_rows.append(values)
            width = max(width, max(values, default=-1) + 1)
    return [[row.get(index, "") for index in range(width)] for row in sparse_rows]


def read_csv(path: Path) -> list[list[str]]:
    raw = path.read_bytes()
    content = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            content = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            pass
    if content is None:
        raise ValueError("Could not decode CSV file.")
    try:
        dialect = csv.Sniffer().sniff(content[:8192], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    return list(csv.reader(content.splitlines(), dialect))


def read_rows(path: Path) -> list[list[str]]:
    # The current source is XLSX content with a .csv extension, so inspect content,
    # not the filename.
    return read_xlsx(path) if zipfile.is_zipfile(path) else read_csv(path)


def number(value: str, integer: bool = False) -> int | float:
    try:
        parsed = float(value.replace(",", "").replace("$", "").strip())
        return int(parsed) if integer else parsed
    except (TypeError, ValueError):
        return 0 if integer else 0.0


def yes(value: str) -> bool:
    return value.strip().lower() in {"yes", "true", "1", "y"}


def at(row: list[str], index: int) -> str:
    return row[index].strip() if index < len(row) else ""


def clean_data(rows: list[list[str]]) -> list[dict]:
    if len(rows) < 2:
        raise ValueError("The input has no product rows.")
    if len(rows[0]) < 20:
        raise ValueError(f"Expected at least 20 columns; found {len(rows[0])}.")

    products: list[dict] = []
    for row_number, row in enumerate(rows[1:], start=1):
        title, product_url = at(row, 0), at(row, 18)
        if not title or not product_url:
            continue
        image_url = at(row, 19).replace("il_120xN.", "il_794xN.")
        products.append({
            "id": row_number,
            "title": title,
            "category": at(row, 1),
            "price": number(at(row, 2)),
            "total_sales": number(at(row, 3), True),
            "seven_days_sales": number(at(row, 4), True),
            "total_revenue": number(at(row, 5)),
            "seven_days_revenue": number(at(row, 6)),
            "total_reviews": number(at(row, 7), True),
            "seven_days_reviews": number(at(row, 8), True),
            "total_favorites": number(at(row, 9), True),
            "seven_days_favorites": number(at(row, 10), True),
            "tags": [tag.strip() for tag in at(row, 11).split(",") if tag.strip()],
            "ship_from": at(row, 12) or "Unknown",
            "release_time": at(row, 13),
            "best_seller": yes(at(row, 14)),
            "etsy_pick": yes(at(row, 15)),
            "raving": yes(at(row, 16)),
            "shop_name": at(row, 17) or "Unknown Shop",
            "product_url": product_url,
            "image_url": image_url,
        })
    if not products:
        raise ValueError("No valid products found.")
    return products


def normalized_header(value: str) -> str:
    return " ".join(value.strip().lower().replace("_", " ").split())


def is_gallery_export(rows: list[list[str]]) -> bool:
    if not rows:
        return False
    headers = {normalized_header(column) for column in rows[0]}
    return {"title", "url", "image url"}.issubset(headers)


def gallery_column_index(rows: list[list[str]], name: str) -> int:
    columns = {normalized_header(column): index for index, column in enumerate(rows[0])}
    if name not in columns:
        raise ValueError(f"Missing required column: {name}")
    return columns[name]


def clean_gallery_data(rows: list[list[str]]) -> list[dict]:
    if len(rows) < 2:
        raise ValueError("The input has no product rows.")
    title_index = gallery_column_index(rows, "title")
    url_index = gallery_column_index(rows, "url")
    image_index = gallery_column_index(rows, "image url")
    products = []
    for row in rows[1:]:
        title, url, image_url = at(row, title_index), at(row, url_index), at(row, image_index)
        if title and url and image_url:
            products.append({"title": title, "url": url, "image_url": image_url})
    if not products:
        raise ValueError("No valid products found. Each row needs title, url, and image_url.")
    return products


def output_path_for(input_path: Path) -> Path:
    if not is_gallery_export(read_rows(input_path)):
        return input_path.with_name(f"{input_path.stem}_bestseller_dashboard.html")
    return input_path.with_name(f"{input_path.stem}_dashboard.html")


def convert(input_path: Path, output_path: Path) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    rows = read_rows(input_path)
    is_gallery = is_gallery_export(rows)
    products = clean_gallery_data(rows) if is_gallery else clean_data(rows)
    # Escape values that could terminate the script tag while preserving Unicode.
    payload = json.dumps(products, ensure_ascii=False).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    template = GALLERY_TEMPLATE if is_gallery else DASHBOARD_TEMPLATE
    if "/* {{DATA_PLACEHOLDER}} */" not in template:
        raise ValueError("Dashboard template data placeholder is missing.")
    variable_name = "MARKETPLACE_PRODUCTS" if is_gallery else "ETSY_DATA"
    item_name = "products"
    title = input_path.stem.replace("_", " ").replace("-", " ").title()
    output = template.replace("{{TITLE}}", title).replace("/* {{DATA_PLACEHOLDER}} */", f"const {variable_name} = {payload};")
    output_path.write_text(output, encoding="utf-8")
    print(f"Created {output_path} ({len(products):,} {item_name}).")
    return len(products)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="CSV or XLSX Etsy export")
    parser.add_argument("-o", "--output", type=Path, help="Output HTML path")
    parser.add_argument("--open", action="store_true", help="Open the resulting dashboard in the default browser")
    args = parser.parse_args()
    output_path = args.output or output_path_for(args.input)
    try:
        convert(args.input, output_path)
        if args.open:
            webbrowser.open(output_path.resolve().as_uri())
        return 0
    except Exception as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
