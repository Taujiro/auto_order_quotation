from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from pedido_app.domain import OrderItem, QuoteLine, SupplierQuote
from pedido_app.excel_io import (
    export_final_workbook,
    generate_quote_templates,
    load_base_order,
    load_supplier_quote,
)
from pedido_app.pricing import build_consolidation
from pedido_app.whatsapp import render_whatsapp_text


def save_base_workbook(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Pedido"
    sheet.append(
        [
            "C\u00f3digo",
            "Saldo Atual",
            "Cat\u00e1logo",
            "Qnt",
            "Marca",
            "SubGrupo",
            "Nome",
            "O",
            "VALOR",
        ]
    )
    sheet.append([1001, 0, "N-001", 2, "ACME", "FILTRO", "Filtro nacional", 0, 10.00])
    sheet.append([1002, 0, "N-002", 1, "ACME", "VELA", "Vela nacional", 5, 0])
    sheet.append([2001, 0, "I-001", 3, "BOSCH", "SENSOR", "Sensor importado", 2, 20.00])
    sheet.append([2002, 0, "I-002", 4, "SKF", "ROLAMENTO", "Rolamento importado", 8, 30.00])
    sheet.append([9999, 0, "X-001", 1, "ERRO", "TESTE", "Origem invalida", 9, 12.00])
    workbook.save(path)


def save_supplier_workbook(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Cotacao"
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    workbook.save(path)


class WorkflowTest(unittest.TestCase):
    def test_load_base_order_classifies_origin_and_reports_issues(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            save_base_workbook(base_path)

            result = load_base_order(base_path)

        self.assertEqual(len(result.items), 5)
        self.assertEqual(result.national_count, 2)
        self.assertEqual(result.imported_count, 2)
        self.assertEqual(result.items[0].origin_label, "Nacional")
        self.assertEqual(result.items[2].origin_label, "Internacional")
        self.assertTrue(any(issue.code == "UNKNOWN_ORIGIN" for issue in result.issues))
        self.assertTrue(any(issue.code == "LAST_PRICE_EMPTY" for issue in result.issues))

    def test_generate_quote_templates_matches_go_and_go_es_layout(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            output_dir = Path(tmp) / "out"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items

            generated = generate_quote_templates(items, output_dir)

            go = load_workbook(generated.go_path, data_only=True)
            go_es = load_workbook(generated.go_es_path, data_only=True)

        self.assertEqual(go.active["A1"].value, "Cat\u00e1logo")
        self.assertEqual(go.active["D1"].value, "Pre\u00e7o GO")
        self.assertEqual(go.active.max_row, 6)
        self.assertEqual(go_es.active["A1"].value, "Cat\u00e1logo")
        self.assertEqual(go_es.active["D1"].value, "Pre\u00e7o GO")
        self.assertEqual(go_es.active["A2"].value, "I-001")
        self.assertEqual(go_es.active["A3"].value, "I-002")
        self.assertEqual(go_es.active["D4"].value, "Pre\u00e7o GO")
        self.assertEqual(go_es.active["E4"].value, "Pre\u00e7o ES")
        self.assertEqual(go_es.active["A5"].value, "N-001")

    def test_load_supplier_quote_reads_go_and_go_es_prices(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            go_path = Path(tmp) / "go.xlsx"
            go_es_path = Path(tmp) / "go_es.xlsx"
            save_supplier_workbook(
                go_path,
                ["Cat\u00e1logo", "Marca", "Qnt", "Pre\u00e7o GO"],
                [["N-001", "ACME", 2, "11,50"], ["I-001", "BOSCH", 3, 19.9]],
            )
            save_supplier_workbook(
                go_es_path,
                ["Cat\u00e1logo", "Marca", "Qnt", "Pre\u00e7o GO"],
                [
                    ["I-001", "BOSCH", 3, 18],
                    [None, None, None, "Pre\u00e7o GO", "Pre\u00e7o ES"],
                    ["N-001", "ACME", 2, 12, 10.5],
                ],
            )

            go_quote = load_supplier_quote(go_path, "Fortlub", "GO")
            go_es_quote = load_supplier_quote(go_es_path, "Disape", "GO_ES")

        self.assertEqual(go_quote.lines[0].location, "GO")
        self.assertEqual(go_quote.lines[0].unit_price, 11.5)
        self.assertEqual([line.location for line in go_es_quote.lines], ["GO", "GO", "ES"])
        self.assertEqual(go_es_quote.lines[-1].unit_price, 10.5)

    def test_consolidation_selects_best_price_and_flags_suspicious_values(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items

        quotes = [
            SupplierQuote(
                supplier_name="Fortlub",
                quote_model="GO",
                lines=[
                    QuoteLine("N-001", "ACME", 2, "GO", 11.5, 2),
                    QuoteLine("I-001", "BOSCH", 3, "GO", 60.0, 3),
                ],
                issues=[],
            ),
            SupplierQuote(
                supplier_name="Disape",
                quote_model="GO_ES",
                lines=[
                    QuoteLine("N-001", "ACME", 2, "ES", 10.5, 5),
                    QuoteLine("I-001", "BOSCH", 3, "GO", 18.0, 2),
                    QuoteLine("N-404", "ACME", 1, "GO", 7.0, 6),
                ],
                issues=[],
            ),
        ]

        consolidated = build_consolidation(items, quotes)

        first = next(line for line in consolidated.lines if line.item.catalog == "N-001")
        imported = next(line for line in consolidated.lines if line.item.catalog == "I-001")
        self.assertEqual(first.best_supplier, "Disape")
        self.assertEqual(first.best_location, "ES")
        self.assertEqual(first.total_price, 21.0)
        self.assertEqual(imported.best_supplier, "Disape")
        self.assertTrue(any(issue.code == "QUOTE_NOT_IN_ORDER" for issue in consolidated.issues))
        self.assertTrue(any(issue.code == "PRICE_VARIATION" for issue in consolidated.issues))

    def test_export_and_whatsapp_outputs_are_usable(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            output_path = Path(tmp) / "final.xlsx"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items
            quote = SupplierQuote(
                supplier_name="Fortlub",
                quote_model="GO",
                lines=[QuoteLine("N-001", "ACME", 2, "GO", 9.5, 2)],
                issues=[],
            )
            consolidated = build_consolidation(items, [quote])

            text = render_whatsapp_text(consolidated)
            export_final_workbook(consolidated, output_path)
            workbook = load_workbook(output_path, data_only=False)

        self.assertIn("Fortlub - GO", text)
        self.assertIn("N-001 | ACME | Qtd 2 | R$ 9,50 | Total R$ 19,00", text)
        self.assertNotIn("1001 | ACME", text)
        self.assertEqual(
            set(workbook.sheetnames),
            {"Consolidado", "Por Distribuidor", "Pend\u00eancias", "Crua", "Base Recebimento"},
        )
        self.assertEqual(workbook["Consolidado"]["A1"].value, "C\u00f3digo")

    def test_export_filters_empty_price_issues_and_keeps_price_variation_supplier(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            output_path = Path(tmp) / "final.xlsx"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items
            quote = SupplierQuote(
                supplier_name="Fortlub",
                quote_model="GO",
                lines=[
                    QuoteLine("N-001", "ACME", 2, "GO", None, 2),
                    QuoteLine("N-002", "ACME", 1, "GO", 0, 3),
                    QuoteLine("I-001", "BOSCH", 3, "GO", 60.0, 4),
                ],
                issues=[],
            )
            consolidated = build_consolidation(items, [quote])

            export_final_workbook(consolidated, output_path)
            workbook = load_workbook(output_path, data_only=False)

        issue_rows = list(workbook["Pend\u00eancias"].iter_rows(min_row=2, values_only=True))
        issue_codes = [row[1] for row in issue_rows]
        self.assertNotIn("EMPTY_PRICE", issue_codes)
        self.assertNotIn("INVALID_PRICE", issue_codes)
        price_variation_rows = [row for row in issue_rows if row[1] == "PRICE_VARIATION"]
        self.assertTrue(price_variation_rows)
        self.assertEqual(price_variation_rows[0][5], "Fortlub")

    def test_export_orders_price_variations_by_largest_absolute_difference(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            output_path = Path(tmp) / "final.xlsx"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items
            quote = SupplierQuote(
                supplier_name="Fortlub",
                quote_model="GO",
                lines=[
                    QuoteLine("N-001", "ACME", 2, "GO", 16.0, 2),
                    QuoteLine("I-001", "BOSCH", 3, "GO", 60.0, 4),
                ],
                issues=[],
            )
            consolidated = build_consolidation(items, [quote])

            export_final_workbook(consolidated, output_path)
            workbook = load_workbook(output_path, data_only=False)

        price_variation_catalogs = [
            row[6]
            for row in workbook["Pend\u00eancias"].iter_rows(min_row=2, values_only=True)
            if row[1] == "PRICE_VARIATION"
        ]
        self.assertEqual(price_variation_catalogs[:2], ["I-001", "N-001"])

    def test_distributor_sheet_uses_print_blocks_for_each_supplier_location(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            output_path = Path(tmp) / "final.xlsx"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items
            quotes = [
                SupplierQuote(
                    supplier_name="Disape",
                    quote_model="GO_ES",
                    lines=[
                        QuoteLine("N-001", "ACME", 2, "GO", 10.0, 2),
                        QuoteLine("N-001", "ACME", 2, "ES", 8.75, 2),
                        QuoteLine("I-001", "BOSCH", 3, "GO", 18.0, 3),
                    ],
                    issues=[],
                ),
                SupplierQuote(
                    supplier_name="DPK",
                    quote_model="GO_ES",
                    lines=[
                        QuoteLine("I-002", "SKF", 4, "GO", 22.0, 4),
                        QuoteLine("N-002", "ACME", 1, "ES", 5.5, 5),
                    ],
                    issues=[],
                ),
            ]
            consolidated = build_consolidation(items, quotes)

            export_final_workbook(consolidated, output_path)
            workbook = load_workbook(output_path, data_only=False)

        distributor_sheet = workbook["Por Distribuidor"]
        first_column = [cell.value for cell in distributor_sheet["A"]]
        self.assertIn("DISAPE ES", first_column)
        self.assertIn("DISAPE GO", first_column)
        self.assertIn("DPK ES", first_column)
        self.assertIn("DPK GO", first_column)
        title_row = first_column.index("DISAPE ES") + 1
        self.assertEqual(
            [distributor_sheet.cell(title_row + 1, column).value for column in range(1, 7)],
            ["C\u00f3digo", "Cat\u00e1logo", "Marca", "Qnt", "Pre\u00e7o", "Total"],
        )

    def test_export_raw_sheet_keeps_all_valid_supplier_prices(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_path = Path(tmp) / "GYN.xlsx"
            output_path = Path(tmp) / "final.xlsx"
            save_base_workbook(base_path)
            items = load_base_order(base_path).items
            quotes = [
                SupplierQuote(
                    supplier_name="Fortlub",
                    quote_model="GO",
                    lines=[QuoteLine("N-001", "ACME", 2, "GO", 9.5, 2)],
                    issues=[],
                ),
                SupplierQuote(
                    supplier_name="Disape",
                    quote_model="GO_ES",
                    lines=[
                        QuoteLine("N-001", "ACME", 2, "GO", 10.0, 2),
                        QuoteLine("N-001", "ACME", 2, "ES", 8.75, 2),
                    ],
                    issues=[],
                ),
            ]
            consolidated = build_consolidation(items, quotes)

            export_final_workbook(consolidated, output_path)
            workbook = load_workbook(output_path, data_only=False)

        raw_sheet = workbook["Crua"]
        headers = [cell.value for cell in raw_sheet[1]]
        self.assertEqual(headers[:5], ["C\u00f3digo", "Cat\u00e1logo", "Marca", "Qnt", "VALOR"])
        self.assertIn("Fortlub", headers)
        self.assertIn("Disape GO", headers)
        self.assertIn("Disape ES", headers)
        first_row = [cell.value for cell in raw_sheet[2]]
        self.assertEqual(first_row[headers.index("Fortlub")], 9.5)
        self.assertEqual(first_row[headers.index("Disape GO")], 10.0)
        self.assertEqual(first_row[headers.index("Disape ES")], 8.75)
        self.assertIn("T Fortlub", headers)
        self.assertIn("T Disape GO", headers)
        self.assertIn("T Disape ES", headers)
        self.assertEqual(
            raw_sheet.cell(2, headers.index("T Fortlub") + 1).value,
            '=IF(F2="","",F2*$D2)',
        )
        self.assertEqual(
            raw_sheet.cell(2, headers.index("T Disape GO") + 1).value,
            '=IF(G2="","",G2*$D2)',
        )

    def test_numeric_identifiers_are_written_as_numbers_when_safe(self) -> None:
        items = [
            OrderItem(
                code="113229",
                catalog="338749",
                quantity=1,
                brand="KYB",
                subgroup="",
                name="",
                origin_code="0",
                origin_label="Nacional",
                last_price=267.29,
                row_number=2,
            ),
            OrderItem(
                code="001234",
                catalog="443225 #",
                quantity=10,
                brand="KYB",
                subgroup="",
                name="",
                origin_code="0",
                origin_label="Nacional",
                last_price=70.90,
                row_number=3,
            ),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            output_dir = Path(tmp) / "templates"
            output_path = Path(tmp) / "final.xlsx"
            generated = generate_quote_templates(items, output_dir)
            quote = SupplierQuote(
                supplier_name="Fortlub",
                quote_model="GO",
                lines=[
                    QuoteLine("338749", "KYB", 1, "GO", 255.56, 2),
                    QuoteLine("443225 #", "KYB", 10, "GO", 82.60, 3),
                ],
                issues=[],
            )
            consolidated = build_consolidation(items, [quote])

            export_final_workbook(consolidated, output_path)
            template = load_workbook(generated.go_path, data_only=True)
            workbook = load_workbook(output_path, data_only=False)

        self.assertEqual(template.active["A2"].value, 338749)
        self.assertEqual(template.active["A2"].data_type, "n")
        self.assertEqual(template.active["A3"].value, "443225 #")
        self.assertEqual(template.active["A3"].data_type, "s")
        raw_sheet = workbook["Crua"]
        self.assertEqual(raw_sheet["A2"].value, 113229)
        self.assertEqual(raw_sheet["A2"].data_type, "n")
        self.assertEqual(raw_sheet["B2"].value, 338749)
        self.assertEqual(raw_sheet["B2"].data_type, "n")
        self.assertEqual(raw_sheet["A3"].value, "001234")
        self.assertEqual(raw_sheet["A3"].data_type, "s")
        self.assertEqual(raw_sheet["B3"].value, "443225 #")
        self.assertEqual(raw_sheet["B3"].data_type, "s")


if __name__ == "__main__":
    unittest.main()
