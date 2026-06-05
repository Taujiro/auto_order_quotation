from __future__ import annotations

import re
import unicodedata
from collections import Counter
from io import BytesIO
from pathlib import Path
from typing import BinaryIO, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .config import (
    BASE_REQUIRED_FIELDS,
    COLUMN_ALIASES,
    IMPORTED_ORIGINS,
    KNOWN_ORIGINS,
    NATIONAL_ORIGINS,
    QUOTE_REQUIRED_FIELDS,
)
from .domain import (
    ConsolidatedOrder,
    GeneratedFiles,
    ImportResult,
    OrderItem,
    QuoteLine,
    SupplierQuote,
    ValidationIssue,
    normalize_key,
)
ExcelInput = str | Path | BinaryIO | BytesIO
RECEIVING_BASE_SHEET_NAME = "Base Recebimento"
RECEIVING_BASE_HEADERS = [
    "Codigo",
    "Catalogo",
    "Marca",
    "Nome",
    "Qtd Pedida",
    "Fornecedor Pedido",
    "Local",
    "Preco Cotado",
    "Total Cotado",
    "Status Cotacao",
]


def load_base_order(file: ExcelInput) -> ImportResult:
    workbook = _open_workbook(file, data_only=True)
    sheet = workbook.active
    header_row, column_map, issues = _detect_header(sheet, BASE_REQUIRED_FIELDS)
    source_name = _source_name(file)
    if header_row is None:
        return ImportResult([], issues, source_name=source_name)

    items: list[OrderItem] = []
    seen_keys: Counter[tuple[str, str]] = Counter()
    blank_run = 0
    for row in range(header_row + 1, min(sheet.max_row, 20000) + 1):
        values = [sheet.cell(row, col).value for col in range(1, min(sheet.max_column, 80) + 1)]
        if not any(value not in (None, "") for value in values):
            blank_run += 1
            if blank_run >= 50:
                break
            continue
        blank_run = 0

        catalog = _text(_cell(sheet, row, column_map, "catalog"))
        brand = _text(_cell(sheet, row, column_map, "brand"))
        code = _text(_cell(sheet, row, column_map, "code"))
        if not catalog and not brand and not code:
            continue

        quantity = parse_number(_cell(sheet, row, column_map, "quantity"))
        if quantity is None or quantity <= 0:
            issues.append(
                ValidationIssue(
                    "INVALID_QUANTITY",
                    "error",
                    "Quantidade vazia, zero ou inválida.",
                    row=row,
                    field="Qnt",
                    catalog=catalog,
                    brand=brand,
                )
            )
            quantity = 0

        origin_code = _origin_code(_cell(sheet, row, column_map, "origin"))
        origin_label = _origin_label(origin_code)
        if origin_code not in KNOWN_ORIGINS:
            issues.append(
                ValidationIssue(
                    "UNKNOWN_ORIGIN",
                    "error",
                    f"Origem desconhecida na coluna O: {origin_code or '(vazio)'}.",
                    row=row,
                    field="O",
                    catalog=catalog,
                    brand=brand,
                )
            )

        last_price = parse_number(_cell(sheet, row, column_map, "last_price"))
        if last_price is None or last_price <= 0:
            issues.append(
                ValidationIssue(
                    "LAST_PRICE_EMPTY",
                    "warning",
                    "Item sem histórico de preço válido em VALOR.",
                    row=row,
                    field="VALOR",
                    catalog=catalog,
                    brand=brand,
                )
            )

        item = OrderItem(
            code=code,
            catalog=catalog,
            quantity=quantity,
            brand=brand,
            subgroup=_text(_cell(sheet, row, column_map, "subgroup")),
            name=_text(_cell(sheet, row, column_map, "name")),
            origin_code=origin_code,
            origin_label=origin_label,
            last_price=last_price,
            row_number=row,
            stock=parse_number(_cell(sheet, row, column_map, "stock")),
        )
        seen_keys[item.key] += 1
        items.append(item)

    duplicate_keys = {key for key, count in seen_keys.items() if count > 1}
    for item in items:
        if item.key in duplicate_keys:
            issues.append(
                ValidationIssue(
                    "DUPLICATE_ITEM_KEY",
                    "error",
                    f"Chave Catálogo + Marca duplicada: {item.catalog} / {item.brand}.",
                    row=item.row_number,
                    catalog=item.catalog,
                    brand=item.brand,
                )
            )

    return ImportResult(items, issues, source_name=source_name, header_row=header_row, column_map=column_map)


def generate_quote_templates(items: Iterable[OrderItem], output_dir: str | Path) -> GeneratedFiles:
    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)
    item_list = list(items)

    go_path = output / "Cotacao GO.xlsx"
    go_es_path = output / "Cotacao GO ES.xlsx"

    go_workbook = Workbook()
    go_sheet = go_workbook.active
    go_sheet.title = "Planilha1"
    _write_header(go_sheet, ["Catálogo", "Marca", "Qnt", "Preço GO"])
    for item in item_list:
        go_sheet.append([_excel_identifier_value(item.catalog), item.brand, item.quantity, None])
    _style_quote_sheet(go_sheet)
    go_workbook.save(go_path)

    go_es_workbook = Workbook()
    go_es_sheet = go_es_workbook.active
    go_es_sheet.title = "Planilha1"
    _write_header(go_es_sheet, ["Catálogo", "Marca", "Qnt", "Preço GO"])
    imported = [item for item in item_list if item.origin_label == "Internacional"]
    national = [item for item in item_list if item.origin_label == "Nacional"]
    for item in imported:
        go_es_sheet.append([_excel_identifier_value(item.catalog), item.brand, item.quantity, None, None])
    separator_row = go_es_sheet.max_row + 1
    go_es_sheet.append([None, None, None, "Preço GO", "Preço ES"])
    for item in national:
        go_es_sheet.append([_excel_identifier_value(item.catalog), item.brand, item.quantity, None, None])
    _style_quote_sheet(go_es_sheet)
    for cell in go_es_sheet[separator_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
    go_es_workbook.save(go_es_path)

    return GeneratedFiles(str(go_path), str(go_es_path))


def load_supplier_quote(file: ExcelInput, supplier_name: str, quote_model: str) -> SupplierQuote:
    quote_model = quote_model.upper().strip()
    workbook = _open_workbook(file, data_only=True)
    sheet = workbook.active
    if quote_model == "GO_ES":
        return _load_go_es_quote(sheet, supplier_name)
    return _load_go_quote(sheet, supplier_name)


def export_final_workbook(consolidated: ConsolidatedOrder, output_path: str | Path) -> str:
    workbook = Workbook()
    consolidated_sheet = workbook.active
    consolidated_sheet.title = "Consolidado"
    distributor_sheet = workbook.create_sheet("Por Distribuidor")
    issues_sheet = workbook.create_sheet("Pendências")
    raw_sheet = workbook.create_sheet("Crua")
    receiving_base_sheet = workbook.create_sheet(RECEIVING_BASE_SHEET_NAME)

    _write_consolidated_sheet(consolidated_sheet, consolidated)
    _write_distributor_sheet(distributor_sheet, consolidated)
    _write_issues_sheet(issues_sheet, consolidated)
    _write_raw_sheet(raw_sheet, consolidated)
    _write_receiving_base_sheet(receiving_base_sheet, consolidated)

    for sheet in workbook.worksheets:
        _autofit(sheet)
        sheet.freeze_panes = "A2"

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    return str(output)


def parse_number(value: object) -> float | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, int | float):
        return float(value)

    text = str(value).strip()
    if not text or text in {"-", "--"}:
        return None
    text = text.replace("R$", "").replace(" ", "")
    text = re.sub(r"[^0-9,.\-]", "", text)
    if not text or text in {"-", ".", ","}:
        return None
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(".", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _load_go_quote(sheet: Worksheet, supplier_name: str) -> SupplierQuote:
    header_row, column_map, issues = _detect_header(sheet, QUOTE_REQUIRED_FIELDS, quote=True)
    if header_row is None:
        return SupplierQuote(supplier_name, "GO", [], issues)
    price_col = column_map.get("price_go") or 4
    lines = _read_quote_rows(sheet, supplier_name, header_row + 1, sheet.max_row, column_map, [("GO", price_col)])
    return SupplierQuote(supplier_name, "GO", lines, issues)


def _load_go_es_quote(sheet: Worksheet, supplier_name: str) -> SupplierQuote:
    header_row, column_map, issues = _detect_header(sheet, QUOTE_REQUIRED_FIELDS, quote=True)
    if header_row is None:
        return SupplierQuote(supplier_name, "GO_ES", [], issues)

    separator_row = _find_go_es_separator(sheet, header_row + 1)
    if separator_row is None:
        issues.append(
            ValidationIssue(
                "GO_ES_SEPARATOR_MISSING",
                "error",
                "Modelo GO ES sem a linha divisória com Preço GO e Preço ES.",
            )
        )
        price_go_col = column_map.get("price_go") or 4
        lines = _read_quote_rows(sheet, supplier_name, header_row + 1, sheet.max_row, column_map, [("GO", price_go_col)])
        return SupplierQuote(supplier_name, "GO_ES", lines, issues)

    first_price_go_col = column_map.get("price_go") or 4
    lines = _read_quote_rows(
        sheet,
        supplier_name,
        header_row + 1,
        separator_row - 1,
        column_map,
        [("GO", first_price_go_col)],
    )
    lines.extend(
        _read_quote_rows(
            sheet,
            supplier_name,
            separator_row + 1,
            sheet.max_row,
            column_map,
            [("GO", 4), ("ES", 5)],
        )
    )
    return SupplierQuote(supplier_name, "GO_ES", lines, issues)


def _read_quote_rows(
    sheet: Worksheet,
    supplier_name: str,
    start_row: int,
    end_row: int,
    column_map: dict[str, int],
    price_columns: list[tuple[str, int]],
) -> list[QuoteLine]:
    lines: list[QuoteLine] = []
    blank_run = 0
    for row in range(start_row, min(end_row, 20000) + 1):
        catalog = _text(_cell(sheet, row, column_map, "catalog"))
        brand = _text(_cell(sheet, row, column_map, "brand"))
        quantity = parse_number(_cell(sheet, row, column_map, "quantity"))
        row_values = [sheet.cell(row, col).value for col in range(1, min(sheet.max_column, 20) + 1)]
        if not any(value not in (None, "") for value in row_values):
            blank_run += 1
            if blank_run >= 50:
                break
            continue
        blank_run = 0
        if not catalog and not brand:
            continue

        for location, price_col in price_columns:
            price = parse_number(sheet.cell(row, price_col).value)
            lines.append(
                QuoteLine(
                    catalog=catalog,
                    brand=brand,
                    quantity=quantity,
                    location=location,
                    unit_price=price,
                    row_number=row,
                    supplier_name=supplier_name,
                )
            )
    return lines


def _find_go_es_separator(sheet: Worksheet, start_row: int) -> int | None:
    for row in range(start_row, min(sheet.max_row, 20000) + 1):
        normalized = [_normalize_header(sheet.cell(row, col).value) for col in range(1, min(sheet.max_column, 20) + 1)]
        if "preco go" in normalized and "preco es" in normalized:
            return row
    return None


def _detect_header(
    sheet: Worksheet, required_fields: tuple[str, ...], quote: bool = False
) -> tuple[int | None, dict[str, int], list[ValidationIssue]]:
    issues: list[ValidationIssue] = []
    best_row: int | None = None
    best_map: dict[str, int] = {}
    best_score = -1

    for row in range(1, min(sheet.max_row, 40) + 1):
        current_map: dict[str, int] = {}
        for col in range(1, min(sheet.max_column, 80) + 1):
            field = _field_for_header(sheet.cell(row, col).value)
            if field and field not in current_map:
                current_map[field] = col
        score = len(set(required_fields) & set(current_map)) * 10 + len(current_map)
        if score > best_score:
            best_score = score
            best_row = row
            best_map = current_map

    missing = [field for field in required_fields if field not in best_map]
    if best_row is None or missing:
        issues.append(
            ValidationIssue(
                "HEADER_NOT_FOUND",
                "error",
                "Cabeçalho obrigatório não encontrado: " + ", ".join(missing or required_fields),
            )
        )
        return None, best_map, issues

    if quote and "price_go" not in best_map:
        best_map["price_go"] = 4
    return best_row, best_map, issues


def _field_for_header(value: object) -> str | None:
    normalized = _normalize_header(value)
    if not normalized:
        return None
    for field, aliases in COLUMN_ALIASES.items():
        normalized_aliases = {_normalize_header(alias) for alias in aliases}
        if normalized in normalized_aliases:
            return field
    return None


def _normalize_header(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    text = "".join(
        char for char in unicodedata.normalize("NFD", text) if unicodedata.category(char) != "Mn"
    )
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _open_workbook(file: ExcelInput, data_only: bool):
    if hasattr(file, "seek"):
        file.seek(0)
    return load_workbook(file, data_only=data_only, read_only=False, keep_links=False)


def _source_name(file: ExcelInput) -> str:
    if isinstance(file, str | Path):
        return Path(file).name
    return getattr(file, "name", "arquivo enviado")


def _cell(sheet: Worksheet, row: int, column_map: dict[str, int], field: str) -> object:
    col = column_map.get(field)
    if not col:
        return None
    return sheet.cell(row, col).value


def _text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _origin_code(value: object) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, int | float):
        if float(value).is_integer():
            return str(int(value))
        return str(value).strip()
    text = str(value).strip()
    parsed = parse_number(text)
    if parsed is not None and parsed.is_integer():
        return str(int(parsed))
    return text


def _origin_label(origin_code: str) -> str:
    if origin_code in NATIONAL_ORIGINS:
        return "Nacional"
    if origin_code in IMPORTED_ORIGINS:
        return "Internacional"
    return "Desconhecida"


def _write_header(sheet: Worksheet, headers: list[str]) -> None:
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")


def _style_quote_sheet(sheet: Worksheet) -> None:
    widths = {"A": 22, "B": 18, "C": 8, "D": 12, "E": 12}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A2"
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center")
    for row in range(2, sheet.max_row + 1):
        for col in (3, 4, 5):
            sheet.cell(row, col).number_format = "#,##0.00" if col in (4, 5) else "0"


def _write_consolidated_sheet(sheet: Worksheet, consolidated: ConsolidatedOrder) -> None:
    headers = [
        "Código",
        "Catálogo",
        "Marca",
        "Qnt",
        "SubGrupo",
        "Nome",
        "Ori N",
        "Origem",
        "VALOR",
        "Menor Fornecedor",
        "Local",
        "Menor Preço",
        "Dif %",
        "Total",
        "Alertas",
    ]
    _write_header(sheet, headers)
    for line in consolidated.lines:
        sheet.append(
            [
                _excel_identifier_value(line.item.code),
                _excel_identifier_value(line.item.catalog),
                line.item.brand,
                line.item.quantity,
                line.item.subgroup,
                line.item.name,
                line.item.origin_code,
                line.item.origin_label,
                line.item.last_price,
                line.best_supplier,
                line.best_location,
                line.best_unit_price,
                line.diff_percent,
                line.total_price,
                "; ".join(issue.message for issue in line.issues),
            ]
        )
    _format_money_percent(sheet, money_cols=(9, 12, 14), percent_cols=(13,))
    _highlight_alert_rows(sheet, alert_col=15)


def _write_distributor_sheet(sheet: Worksheet, consolidated: ConsolidatedOrder) -> None:
    grouped: dict[tuple[str, str], list[list[object]]] = {}
    for line in consolidated.lines:
        offer = line.best_offer
        if not offer:
            continue
        group_key = (offer.supplier_name, offer.location)
        grouped.setdefault(group_key, []).append(
            [
                _excel_identifier_value(line.item.code),
                _excel_identifier_value(line.item.catalog),
                line.item.brand,
                line.item.quantity,
                offer.unit_price,
                offer.unit_price * line.item.quantity,
            ]
        )

    for supplier, location in sorted(grouped, key=lambda item: (normalize_key(item[0]), normalize_key(item[1]))):
        title = _supplier_location_label(supplier, location, consolidated).upper()
        sheet.append([title])
        title_row = sheet.max_row
        sheet.cell(title_row, 1).font = Font(bold=True, color="FFFFFF")
        sheet.cell(title_row, 1).fill = PatternFill("solid", fgColor="548235")
        _write_header(sheet, ["Código", "Catálogo", "Marca", "Qnt", "Preço", "Total"])
        for row in sorted(grouped[(supplier, location)], key=lambda item: (normalize_key(item[2]), normalize_key(item[1]))):
            sheet.append(row)
        sheet.append([])
    _format_money_percent(sheet, money_cols=(5, 6), percent_cols=())


def _write_issues_sheet(sheet: Worksheet, consolidated: ConsolidatedOrder) -> None:
    _write_header(sheet, ["Severidade", "Código", "Mensagem", "Linha", "Campo", "Fornecedor", "Catálogo", "Marca"])
    for issue in _sorted_exportable_issues(consolidated.issues):
        sheet.append(
            [
                issue.severity,
                issue.code,
                issue.message,
                issue.row,
                issue.field,
                issue.supplier_name,
                issue.catalog,
                issue.brand,
            ]
        )

def _write_raw_sheet(sheet: Worksheet, consolidated: ConsolidatedOrder) -> None:
    price_headers = _raw_price_headers(consolidated)
    total_headers = [f"T {header}" for header in price_headers]
    headers = ["Código", "Catálogo", "Marca", "Qnt", "VALOR", *price_headers, *total_headers]
    _write_header(sheet, headers)

    for line in consolidated.lines:
        prices = {header: None for header in price_headers}
        for offer in line.offers:
            header = _raw_price_header(offer.supplier_name, offer.location, consolidated)
            prices[header] = offer.unit_price
        sheet.append(
            [
                _excel_identifier_value(line.item.code),
                _excel_identifier_value(line.item.catalog),
                line.item.brand,
                line.item.quantity,
                line.item.last_price,
                *[prices[header] for header in price_headers],
                *[
                    _raw_total_formula(row=sheet.max_row + 1, price_column=6 + index)
                    for index, _ in enumerate(price_headers)
                ],
            ]
        )
    money_columns = tuple(range(5, 5 + (len(price_headers) * 2) + 1))
    _format_money_percent(sheet, money_cols=money_columns, percent_cols=())


def _write_receiving_base_sheet(sheet: Worksheet, consolidated: ConsolidatedOrder) -> None:
    _write_header(sheet, RECEIVING_BASE_HEADERS)
    for line in consolidated.lines:
        status = "Cotado" if line.best_offer else "Sem Cotacao"
        sheet.append(
            [
                _excel_identifier_value(line.item.code),
                _excel_identifier_value(line.item.catalog),
                line.item.brand,
                line.item.name,
                line.item.quantity,
                line.best_supplier or "",
                line.best_location or "",
                line.best_unit_price,
                line.total_price,
                status,
            ]
        )
    _format_money_percent(sheet, money_cols=(8, 9), percent_cols=())


def _sorted_exportable_issues(issues: list[ValidationIssue]) -> list[ValidationIssue]:
    ignored_codes = {"EMPTY_PRICE", "INVALID_PRICE"}
    exportable = [issue for issue in issues if issue.code not in ignored_codes]
    return sorted(
        exportable,
        key=lambda issue: (
            0 if issue.code == "PRICE_VARIATION" else 1,
            -_price_variation_abs(issue),
            issue.supplier_name or "",
            issue.catalog or "",
            issue.brand or "",
        ),
    )


def _raw_price_headers(consolidated: ConsolidatedOrder) -> list[str]:
    headers: list[str] = []
    seen: set[str] = set()
    for quote in consolidated.quotes:
        for line in quote.lines:
            if line.unit_price is None or line.unit_price <= 0:
                continue
            header = _supplier_location_label(quote.supplier_name, line.location, consolidated)
            if header not in seen:
                headers.append(header)
                seen.add(header)
    return headers


def _raw_price_header(supplier_name: str, location: str, consolidated: ConsolidatedOrder) -> str:
    return _supplier_location_label(supplier_name, location, consolidated)


def _supplier_location_label(supplier_name: str, location: str, consolidated: ConsolidatedOrder) -> str:
    supplier_locations = {
        line.location
        for quote in consolidated.quotes
        for line in quote.lines
        if quote.supplier_name == supplier_name and line.unit_price is not None and line.unit_price > 0
    }
    if supplier_locations == {"GO"}:
        return supplier_name
    return f"{supplier_name} {location}"


def _raw_total_formula(row: int, price_column: int) -> str:
    price_letter = get_column_letter(price_column)
    return f'=IF({price_letter}{row}="","",{price_letter}{row}*$D{row})'


def _price_variation_abs(issue: ValidationIssue) -> float:
    if issue.code != "PRICE_VARIATION":
        return 0
    match = re.search(r"varia\s+(-?\d+(?:\.\d+)?)%", issue.message)
    if not match:
        return 0
    return abs(float(match.group(1)))


def _excel_identifier_value(value: object) -> object:
    text = _text(value)
    if re.fullmatch(r"\d+", text) and (len(text) == 1 or not text.startswith("0")):
        return int(text)
    return text


def _format_money_percent(sheet: Worksheet, money_cols: tuple[int, ...], percent_cols: tuple[int, ...]) -> None:
    for row in range(2, sheet.max_row + 1):
        for col in money_cols:
            sheet.cell(row, col).number_format = 'R$ #,##0.00'
        for col in percent_cols:
            sheet.cell(row, col).number_format = "0.00%"


def _highlight_alert_rows(sheet: Worksheet, alert_col: int) -> None:
    fill = PatternFill("solid", fgColor="FFF2CC")
    for row in range(2, sheet.max_row + 1):
        if sheet.cell(row, alert_col).value:
            for col in range(1, sheet.max_column + 1):
                sheet.cell(row, col).fill = fill


def _autofit(sheet: Worksheet) -> None:
    for column in range(1, sheet.max_column + 1):
        letter = get_column_letter(column)
        max_len = 0
        for row in range(1, min(sheet.max_row, 200) + 1):
            value = sheet.cell(row, column).value
            if value is not None:
                max_len = max(max_len, len(str(value)))
        sheet.column_dimensions[letter].width = max(8, min(max_len + 2, 60))
