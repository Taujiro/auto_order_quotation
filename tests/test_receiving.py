from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from pedido_app.domain import OrderItem, QuoteLine, SupplierQuote
from pedido_app.excel_io import export_final_workbook
from pedido_app.nfe_xml import load_nfe_xmls
from pedido_app.pricing import build_consolidation
from pedido_app.receiving import (
    RECEIVING_BASE_SHEET,
    check_receiving,
    export_receiving_workbook,
    load_receiving_base,
)


def nfe_xml(
    number: str,
    supplier: str,
    items: list[tuple[str, str, str, float, float]],
) -> str:
    product_xml = "\n".join(
        f"""
        <det nItem="{index}">
          <prod>
            <cProd>{code}</cProd>
            <xProd>{description}</xProd>
            <uCom>UN</uCom>
            <qCom>{quantity:.4f}</qCom>
            <vUnCom>{unit_price:.4f}</vUnCom>
            <vProd>{quantity * unit_price:.2f}</vProd>
          </prod>
        </det>
        """
        for index, (code, _brand, description, quantity, unit_price) in enumerate(items, start=1)
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
    <nfeProc xmlns="http://www.portalfiscal.inf.br/nfe">
      <NFe>
        <infNFe>
          <ide><nNF>{number}</nNF></ide>
          <emit><xNome>{supplier}</xNome></emit>
          {product_xml}
        </infNFe>
      </NFe>
    </nfeProc>
    """


def sample_consolidated_order():
    items = [
        OrderItem("1001", "N-001", 2, "ACME", "", "Filtro ACME", "0", "Nacional", 10.0, 2),
        OrderItem("1002", "N-002", 4, "BOSCH", "", "Vela Bosch", "0", "Nacional", 20.0, 3),
        OrderItem("1003", "N-003", 3, "SKF", "", "Rolamento SKF", "0", "Nacional", 30.0, 4),
        OrderItem("1004", "N-004", 1, "KYB", "", "Amortecedor KYB", "0", "Nacional", 40.0, 5),
        OrderItem("1005", "N-005", 5, "NGK", "", "Sem cotacao NGK", "0", "Nacional", 50.0, 6),
    ]
    quotes = [
        SupplierQuote(
            "Fortlub",
            "GO",
            [
                QuoteLine("N-001", "ACME", 2, "GO", 9.5, 2),
                QuoteLine("N-002", "BOSCH", 4, "GO", 18.0, 3),
                QuoteLine("N-003", "SKF", 3, "GO", 28.0, 4),
                QuoteLine("N-004", "KYB", 1, "GO", 39.0, 5),
            ],
        ),
        SupplierQuote(
            "Disape",
            "GO",
            [
                QuoteLine("N-001", "ACME", 2, "GO", 10.0, 2),
                QuoteLine("N-003", "SKF", 3, "GO", 29.0, 4),
            ],
        ),
    ]
    return build_consolidation(items, quotes)


class ReceivingTest(unittest.TestCase):
    def test_export_final_workbook_adds_receiving_base_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            output_path = Path(tmp) / "pedido.xlsx"
            export_final_workbook(sample_consolidated_order(), output_path)
            workbook = load_workbook(output_path, data_only=True)

        self.assertIn(RECEIVING_BASE_SHEET, workbook.sheetnames)
        sheet = workbook[RECEIVING_BASE_SHEET]
        headers = [cell.value for cell in sheet[1]]
        self.assertEqual(
            headers,
            [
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
            ],
        )
        sem_cotacao = next(row for row in sheet.iter_rows(min_row=2, values_only=True) if row[1] == "N-005")
        self.assertEqual(sem_cotacao[9], "Sem Cotacao")

    def test_load_nfe_xml_extracts_invoice_supplier_and_items(self) -> None:
        xml = nfe_xml("12345", "Fortlub", [("N-001", "ACME", "Filtro ACME", 2, 9.5)])

        invoices = load_nfe_xmls([xml.encode("utf-8")])

        self.assertEqual(len(invoices), 1)
        self.assertEqual(invoices[0].number, "12345")
        self.assertEqual(invoices[0].supplier_name, "Fortlub")
        self.assertEqual(invoices[0].items[0].product_code, "N-001")
        self.assertEqual(invoices[0].items[0].quantity, 2)
        self.assertEqual(invoices[0].items[0].unit_price, 9.5)

    def test_check_receiving_classifies_exact_partial_pending_supplier_price_extra_and_probable(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            order_path = Path(tmp) / "pedido.xlsx"
            export_final_workbook(sample_consolidated_order(), order_path)
            base = load_receiving_base(order_path)

        invoices = load_nfe_xmls(
            [
                nfe_xml(
                    "1",
                    "Fortlub",
                    [
                        ("N-001", "ACME", "Filtro ACME", 2, 9.5),
                        ("N-002", "BOSCH", "Vela Bosch", 2, 18.0),
                        ("N-003", "SKF", "Rolamento SKF", 3, 30.0),
                        ("ALT-004", "KYB", "Amortecedor KYB", 1, 39.0),
                        ("EXTRA-1", "ZZZ", "Item fora do pedido", 1, 99.0),
                    ],
                ).encode("utf-8"),
                nfe_xml("2", "Disape", [("N-001", "ACME", "Filtro ACME", 1, 10.0)]).encode("utf-8"),
            ]
        )

        result = check_receiving(base, invoices)

        by_catalog = {row.catalog: row for row in result.order_rows}
        self.assertEqual(by_catalog["N-001"].status, "Divergencia de Fornecedor")
        self.assertEqual(by_catalog["N-002"].status, "Parcial")
        self.assertEqual(by_catalog["N-002"].pending_quantity, 2)
        self.assertEqual(by_catalog["N-003"].status, "Divergencia de Preco")
        self.assertEqual(by_catalog["N-004"].status, "Provavel Mesmo Item")
        self.assertEqual(by_catalog["N-005"].status, "Sem Cotacao")
        self.assertEqual(result.extra_items[0].status, "Item a Mais")

    def test_export_receiving_workbook_creates_status_sheets_and_colors(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            order_path = Path(tmp) / "pedido.xlsx"
            output_path = Path(tmp) / "recebimento.xlsx"
            export_final_workbook(sample_consolidated_order(), order_path)
            base = load_receiving_base(order_path)
            invoices = load_nfe_xmls(
                [
                    nfe_xml(
                        "1",
                        "Fortlub",
                        [
                            ("N-001", "ACME", "Filtro ACME", 2, 9.5),
                            ("N-002", "BOSCH", "Vela Bosch", 2, 18.0),
                        ],
                    ).encode("utf-8")
                ]
            )
            result = check_receiving(base, invoices)

            export_receiving_workbook(result, output_path)
            workbook = load_workbook(output_path, data_only=False)

        self.assertEqual(
            set(workbook.sheetnames),
            {"Resumo", "Recebidos", "Pendentes", "Divergencias", "Itens a Mais", "Provaveis"},
        )
        self.assertEqual(workbook["Resumo"]["A1"].value, "Status")
        self.assertGreater(workbook["Pendentes"].max_row, 1)
        self.assertEqual(workbook["Recebidos"]["A2"].fill.fgColor.rgb, "FFC6EFCE")


if __name__ == "__main__":
    unittest.main()
