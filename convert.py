"""Convert supported Etsy CSV/XLSX exports into standalone HTML dashboards."""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


ROOT = Path(__file__).resolve().parent
TEMPLATE_PATH = ROOT / "template.html"
LISTINGS_TEMPLATE_PATH = ROOT / "listings_template.html"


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


def is_simple_listing_export(rows: list[list[str]]) -> bool:
    if not rows:
        return False
    headers = {normalized_header(column) for column in rows[0]}
    return "title" in headers and ("url" in headers or "link" in headers) and (
        "image url" in headers or "image" in headers or "image link" in headers
    )


def listing_column_index(rows: list[list[str]], *names: str) -> int:
    columns = {normalized_header(column): index for index, column in enumerate(rows[0])}
    for name in names:
        if name in columns:
            return columns[name]
    raise ValueError(f"Missing required column. Expected one of: {', '.join(names)}")


def clean_simple_listing_data(rows: list[list[str]]) -> list[dict]:
    if len(rows) < 2:
        raise ValueError("The input has no listing rows.")
    title_index = listing_column_index(rows, "title", "listing title")
    url_index = listing_column_index(rows, "url", "link", "listing url")
    image_index = listing_column_index(rows, "image url", "image", "image link", "thumbnail")
    listings = []
    for row in rows[1:]:
        title, url, image_url = at(row, title_index), at(row, url_index), at(row, image_index)
        if title and url and image_url:
            listings.append({"title": title, "url": url, "image_url": image_url})
    if not listings:
        raise ValueError("No valid listings found. Each row needs Title, URL, and Image URL.")
    return listings


def output_path_for(input_path: Path) -> Path:
    if is_simple_listing_export(read_rows(input_path)):
        stem = input_path.stem
        if not stem.lower().startswith("etsy_"):
            stem = f"etsy_{stem}"
        return input_path.with_name(f"{stem}_dashboard.html")
    return input_path.with_name(f"{input_path.stem}_dashboard.html")


def convert(input_path: Path, output_path: Path) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    rows = read_rows(input_path)
    is_simple_listing = is_simple_listing_export(rows)
    template_path = LISTINGS_TEMPLATE_PATH if is_simple_listing else TEMPLATE_PATH
    if not template_path.is_file():
        raise FileNotFoundError(f"Template not found: {template_path}")
    products = clean_simple_listing_data(rows) if is_simple_listing else clean_data(rows)
    # Escape values that could terminate the script tag while preserving Unicode.
    payload = json.dumps(products, ensure_ascii=False).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    template = template_path.read_text(encoding="utf-8")
    if "/* {{DATA_PLACEHOLDER}} */" not in template:
        raise ValueError("Dashboard template data placeholder is missing.")
    variable_name = "ETSY_LISTINGS" if is_simple_listing else "ETSY_DATA"
    item_name = "listings" if is_simple_listing else "products"
    output_path.write_text(template.replace("/* {{DATA_PLACEHOLDER}} */", f"const {variable_name} = {payload};"), encoding="utf-8")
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
