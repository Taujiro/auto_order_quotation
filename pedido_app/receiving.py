from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import BinaryIO

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .domain import normalize_key
from .excel_io import parse_number
from .nfe_xml import NFeInvoice, NFeItem


RECEIVING_BASE_SHEET = "Base Recebimento"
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


@dataclass(frozen=True)
class ReceivingBaseLine:
    code: str
    catalog: str
    brand: str
    name: str
    ordered_quantity: float
    expected_supplier: str
    location: str
    quoted_price: float | None
    quoted_total: float | None
    quote_status: str


@dataclass(frozen=True)
class ReceivingRow:
    status: str
    code: str
    catalog: str
    brand: str
    name: str
    ordered_quantity: float
    received_quantity: float
    pending_quantity: float
    expected_supplier: str
    invoice_supplier: str
    location: str
    quoted_price: float | None
    invoice_price: float | None
    invoice_number: str
    invoice_product_code: str
    invoice_description: str
    note: str = ""


@dataclass(frozen=True)
class ReceivingResult:
    order_rows: list[ReceivingRow]
    extra_items: list[ReceivingRow]

    @property
    def rows(self) -> list[ReceivingRow]:
        return [*self.order_rows, *self.extra_items]

    def counts(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for row in self.rows:
            counts[row.status] = counts.get(row.status, 0) + 1
        return counts


def load_receiving_base(file: str | Path | BinaryIO) -> list[ReceivingBaseLine]:
    workbook = load_workbook(file, data_only=True)
    if RECEIVING_BASE_SHEET not in workbook.sheetnames:
        raise ValueError(f"Aba {RECEIVING_BASE_SHEET} nao encontrada.")
    sheet = workbook[RECEIVING_BASE_SHEET]
    headers = [str(cell.value or "").strip() for cell in sheet[1]]
    index = {header: position for position, header in enumerate(headers)}
    missing = [header for header in RECEIVING_BASE_HEADERS if header not in index]
    if missing:
        raise ValueError("Base Recebimento sem colunas: " + ", ".join(missing))

    lines: list[ReceivingBaseLine] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not any(value not in (None, "") for value in row):
            continue
        lines.append(
            ReceivingBaseLine(
                code=_text(row[index["Codigo"]]),
                catalog=_text(row[index["Catalogo"]]),
                brand=_text(row[index["Marca"]]),
                name=_text(row[index["Nome"]]),
                ordered_quantity=parse_number(row[index["Qtd Pedida"]]) or 0,
                expected_supplier=_text(row[index["Fornecedor Pedido"]]),
                location=_text(row[index["Local"]]),
                quoted_price=parse_number(row[index["Preco Cotado"]]),
                quoted_total=parse_number(row[index["Total Cotado"]]),
                quote_status=_text(row[index["Status Cotacao"]]),
            )
        )
    return lines


def check_receiving(base_lines: list[ReceivingBaseLine], invoices: list[NFeInvoice]) -> ReceivingResult:
    available_items = [
        {"invoice": invoice, "item": item, "used": False}
        for invoice in invoices
        for item in invoice.items
    ]
    exact_by_code: dict[str, list[dict[str, object]]] = {}
    for entry in available_items:
        item = entry["item"]
        assert isinstance(item, NFeItem)
        exact_by_code.setdefault(normalize_key(item.product_code), []).append(entry)

    order_rows: list[ReceivingRow] = []
    for base in base_lines:
        if base.quote_status == "Sem Cotacao":
            order_rows.append(_row_from_base(base, "Sem Cotacao", note="Item sem fornecedor vencedor."))
            continue

        matched_entries = _consume_exact_matches(base, exact_by_code)
        if matched_entries:
            order_rows.append(_classify_exact_match(base, matched_entries))
            continue

        probable = _consume_probable_match(base, available_items)
        if probable:
            order_rows.append(_row_for_entry(base, probable, "Provavel Mesmo Item", "Codigo diferente; revisar."))
            continue

        order_rows.append(_row_from_base(base, "Pendente", note="Item cotado nao encontrado nos XMLs."))

    extra_rows: list[ReceivingRow] = []
    for entry in available_items:
        if entry["used"]:
            continue
        invoice = entry["invoice"]
        item = entry["item"]
        assert isinstance(invoice, NFeInvoice)
        assert isinstance(item, NFeItem)
        extra_rows.append(
            ReceivingRow(
                status="Item a Mais",
                code="",
                catalog="",
                brand="",
                name="",
                ordered_quantity=0,
                received_quantity=item.quantity,
                pending_quantity=0,
                expected_supplier="",
                invoice_supplier=invoice.supplier_name,
                location="",
                quoted_price=None,
                invoice_price=item.unit_price,
                invoice_number=invoice.number,
                invoice_product_code=item.product_code,
                invoice_description=item.description,
                note="Item do XML nao encontrado no pedido.",
            )
        )
    return ReceivingResult(order_rows, extra_rows)


def export_receiving_workbook(result: ReceivingResult, output_path: str | Path) -> str:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Resumo"
    received = workbook.create_sheet("Recebidos")
    pending = workbook.create_sheet("Pendentes")
    divergences = workbook.create_sheet("Divergencias")
    extras = workbook.create_sheet("Itens a Mais")
    probable = workbook.create_sheet("Provaveis")

    _write_summary(summary, result)
    _write_rows(received, [row for row in result.order_rows if row.status == "Recebido OK"])
    _write_rows(pending, [row for row in result.order_rows if row.status in {"Pendente", "Sem Cotacao", "Parcial"}])
    _write_rows(
        divergences,
        [
            row
            for row in result.order_rows
            if row.status in {"Divergencia de Preco", "Divergencia de Fornecedor"}
        ],
    )
    _write_rows(extras, result.extra_items)
    _write_rows(probable, [row for row in result.order_rows if row.status == "Provavel Mesmo Item"])

    for sheet in workbook.worksheets:
        _autofit(sheet)
        sheet.freeze_panes = "A2"

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    return str(output)


def _consume_exact_matches(base: ReceivingBaseLine, exact_by_code: dict[str, list[dict[str, object]]]) -> list[dict[str, object]]:
    keys = [normalize_key(base.catalog), normalize_key(base.code)]
    matches: list[dict[str, object]] = []
    for key in keys:
        if not key:
            continue
        for entry in exact_by_code.get(key, []):
            if not entry["used"]:
                entry["used"] = True
                matches.append(entry)
    return matches


def _classify_exact_match(base: ReceivingBaseLine, entries: list[dict[str, object]]) -> ReceivingRow:
    received_quantity = sum(_entry_item(entry).quantity for entry in entries)
    first = entries[0]
    item = _entry_item(first)
    invoice_numbers = "; ".join(_entry_invoice(entry).number for entry in entries)
    invoice_suppliers = "; ".join(dict.fromkeys(_entry_invoice(entry).supplier_name for entry in entries))
    pending_quantity = max(base.ordered_quantity - received_quantity, 0)
    status = "Recebido OK"
    note = ""
    if any(not _same_supplier(base.expected_supplier, _entry_invoice(entry).supplier_name) for entry in entries):
        status = "Divergencia de Fornecedor"
        note = "Fornecedor da nota diferente do fornecedor vencedor."
    elif base.quoted_price is not None and not _same_price(base.quoted_price, item.unit_price):
        status = "Divergencia de Preco"
        note = "Preco da nota diferente do preco cotado."
    elif pending_quantity > 0:
        status = "Parcial"
        note = "Quantidade recebida menor que a quantidade pedida."
    return ReceivingRow(
        status=status,
        code=base.code,
        catalog=base.catalog,
        brand=base.brand,
        name=base.name,
        ordered_quantity=base.ordered_quantity,
        received_quantity=received_quantity,
        pending_quantity=pending_quantity,
        expected_supplier=base.expected_supplier,
        invoice_supplier=invoice_suppliers,
        location=base.location,
        quoted_price=base.quoted_price,
        invoice_price=item.unit_price,
        invoice_number=invoice_numbers,
        invoice_product_code=item.product_code,
        invoice_description=item.description,
        note=note,
    )


def _consume_probable_match(base: ReceivingBaseLine, entries: list[dict[str, object]]) -> dict[str, object] | None:
    for entry in entries:
        if entry["used"]:
            continue
        item = _entry_item(entry)
        if base.quoted_price is None or not _same_price(base.quoted_price, item.unit_price):
            continue
        haystack = normalize_key(f"{item.description} {item.product_code}")
        if normalize_key(base.brand) and normalize_key(base.brand) in haystack:
            entry["used"] = True
            return entry
        if normalize_key(base.name) and normalize_key(base.name) in haystack:
            entry["used"] = True
            return entry
    return None


def _row_for_entry(base: ReceivingBaseLine, entry: dict[str, object], status: str, note: str) -> ReceivingRow:
    invoice = _entry_invoice(entry)
    item = _entry_item(entry)
    pending_quantity = max(base.ordered_quantity - item.quantity, 0)
    return ReceivingRow(
        status=status,
        code=base.code,
        catalog=base.catalog,
        brand=base.brand,
        name=base.name,
        ordered_quantity=base.ordered_quantity,
        received_quantity=item.quantity,
        pending_quantity=pending_quantity,
        expected_supplier=base.expected_supplier,
        invoice_supplier=invoice.supplier_name,
        location=base.location,
        quoted_price=base.quoted_price,
        invoice_price=item.unit_price,
        invoice_number=invoice.number,
        invoice_product_code=item.product_code,
        invoice_description=item.description,
        note=note,
    )


def _row_from_base(base: ReceivingBaseLine, status: str, note: str = "") -> ReceivingRow:
    return ReceivingRow(
        status=status,
        code=base.code,
        catalog=base.catalog,
        brand=base.brand,
        name=base.name,
        ordered_quantity=base.ordered_quantity,
        received_quantity=0,
        pending_quantity=base.ordered_quantity,
        expected_supplier=base.expected_supplier,
        invoice_supplier="",
        location=base.location,
        quoted_price=base.quoted_price,
        invoice_price=None,
        invoice_number="",
        invoice_product_code="",
        invoice_description="",
        note=note,
    )


def _write_summary(sheet, result: ReceivingResult) -> None:
    _write_header(sheet, ["Status", "Quantidade"])
    for status, count in sorted(result.counts().items()):
        sheet.append([status, count])


def _write_rows(sheet, rows: list[ReceivingRow]) -> None:
    headers = [
        "Status",
        "Codigo",
        "Catalogo",
        "Marca",
        "Nome",
        "Qtd Pedida",
        "Qtd Recebida",
        "Qtd Pendente",
        "Fornecedor Pedido",
        "Fornecedor NF",
        "Local",
        "Preco Cotado",
        "Preco NF",
        "Nota Fiscal",
        "Codigo XML",
        "Descricao XML",
        "Observacao",
    ]
    _write_header(sheet, headers)
    for row in rows:
        sheet.append(
            [
                row.status,
                row.code,
                row.catalog,
                row.brand,
                row.name,
                row.ordered_quantity,
                row.received_quantity,
                row.pending_quantity,
                row.expected_supplier,
                row.invoice_supplier,
                row.location,
                row.quoted_price,
                row.invoice_price,
                row.invoice_number,
                row.invoice_product_code,
                row.invoice_description,
                row.note,
            ]
        )
        fill = _fill_for_status(row.status)
        for cell in sheet[sheet.max_row]:
            cell.fill = fill
    _format_money(sheet, (12, 13))


def _write_header(sheet, headers: list[str]) -> None:
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")


def _fill_for_status(status: str) -> PatternFill:
    colors = {
        "Recebido OK": "FFC6EFCE",
        "Parcial": "FFFFEB9C",
        "Provavel Mesmo Item": "FFFFEB9C",
        "Divergencia de Preco": "FFFFC7CE",
        "Divergencia de Fornecedor": "FFFFC7CE",
        "Pendente": "FFFCE4D6",
        "Sem Cotacao": "FFD9EAD3",
        "Item a Mais": "FFF4CCCC",
    }
    return PatternFill("solid", fgColor=colors.get(status, "FFFFFFFF"))


def _format_money(sheet, columns: tuple[int, ...]) -> None:
    for row in range(2, sheet.max_row + 1):
        for column in columns:
            sheet.cell(row, column).number_format = 'R$ #,##0.00'


def _autofit(sheet) -> None:
    for column in range(1, sheet.max_column + 1):
        max_len = 0
        for row in range(1, min(sheet.max_row, 200) + 1):
            value = sheet.cell(row, column).value
            if value is not None:
                max_len = max(max_len, len(str(value)))
        sheet.column_dimensions[get_column_letter(column)].width = max(8, min(max_len + 2, 55))


def _entry_invoice(entry: dict[str, object]) -> NFeInvoice:
    invoice = entry["invoice"]
    assert isinstance(invoice, NFeInvoice)
    return invoice


def _entry_item(entry: dict[str, object]) -> NFeItem:
    item = entry["item"]
    assert isinstance(item, NFeItem)
    return item


def _same_supplier(expected: str, actual: str) -> bool:
    return normalize_key(expected) and normalize_key(expected) in normalize_key(actual)


def _same_price(expected: float, actual: float) -> bool:
    return abs(expected - actual) <= 0.01


def _text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()
