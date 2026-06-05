from __future__ import annotations

import tempfile
from pathlib import Path

from .config import AppSettings
from .domain import ConsolidatedOrder, ImportResult, SupplierQuote, ValidationIssue
from .excel_io import (
    export_final_workbook,
    generate_quote_templates,
    load_base_order,
    load_supplier_quote,
)
from .nfe_xml import load_nfe_xmls
from .pricing import build_consolidation
from .receiving import check_receiving, export_receiving_workbook, load_receiving_base
from .whatsapp import render_whatsapp_text


def main() -> None:
    try:
        import pandas as pd
        import streamlit as st
    except ImportError as exc:
        missing = exc.name or "streamlit"
        raise SystemExit(
            f"Dependência ausente: {missing}. Execute run_app.bat ou instale os pacotes de requirements.txt."
        ) from exc

    st.set_page_config(page_title="Pedido Distribuidor", layout="wide")
    _init_state(st)

    st.title("Pedido Distribuidor")
    st.caption("Conferência local de pedidos, cotações e saída para WhatsApp.")

    with st.sidebar:
        st.header("Configuração")
        limit_percent = st.number_input(
            "Alerta de variação contra VALOR (%)",
            min_value=1,
            max_value=500,
            value=50,
            step=5,
        )
        st.session_state.settings = AppSettings(price_variation_limit=limit_percent / 100)
        if st.button("Limpar sessão"):
            for key in ("base_result", "quotes", "consolidated", "generated_templates"):
                st.session_state.pop(key, None)
            st.rerun()

    tab_base, tab_templates, tab_quotes, tab_review, tab_export, tab_receiving = st.tabs(
        ["1. Pedido", "2. Cotações", "3. Respostas", "4. Conferência", "5. Exportar", "6. Recebimento"]
    )

    with tab_base:
        _render_base_tab(st, pd)
    with tab_templates:
        _render_templates_tab(st)
    with tab_quotes:
        _render_quotes_tab(st, pd)
    with tab_review:
        _render_review_tab(st, pd)
    with tab_export:
        _render_export_tab(st)
    with tab_receiving:
        _render_receiving_tab(st, pd)


def _init_state(st) -> None:
    st.session_state.setdefault("quotes", [])
    st.session_state.setdefault("settings", AppSettings())


def _render_base_tab(st, pd) -> None:
    st.subheader("Importar arquivo base")
    uploaded = st.file_uploader("Arquivo GYN dd.mm.xlsx", type=["xlsx"], key="base_upload")
    if uploaded is not None and st.button("Ler pedido base", type="primary"):
        result = load_base_order(uploaded)
        st.session_state.base_result = result
        st.session_state.consolidated = None

    result: ImportResult | None = st.session_state.get("base_result")
    if not result:
        st.info("Envie o arquivo base para começar.")
        return

    col_a, col_b, col_c = st.columns(3)
    col_a.metric("Itens", len(result.items))
    col_b.metric("Nacionais", result.national_count)
    col_c.metric("Importados", result.imported_count)

    st.dataframe(pd.DataFrame(_items_rows(result.items)).head(50), use_container_width=True)
    _show_issues(st, pd, result.issues)


def _render_templates_tab(st) -> None:
    st.subheader("Gerar planilhas de cotação")
    result: ImportResult | None = st.session_state.get("base_result")
    if not result:
        st.info("Importe o pedido base primeiro.")
        return

    if st.button("Gerar Cotação GO e Cotação GO ES", type="primary"):
        with tempfile.TemporaryDirectory() as tmp:
            generated = generate_quote_templates(result.items, tmp)
            st.session_state.generated_templates = {
                "go": Path(generated.go_path).read_bytes(),
                "go_es": Path(generated.go_es_path).read_bytes(),
            }

    generated = st.session_state.get("generated_templates")
    if generated:
        col_a, col_b = st.columns(2)
        col_a.download_button(
            "Baixar Cotação GO.xlsx",
            data=generated["go"],
            file_name="Cotacao GO.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        col_b.download_button(
            "Baixar Cotação GO ES.xlsx",
            data=generated["go_es"],
            file_name="Cotacao GO ES.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


def _render_quotes_tab(st, pd) -> None:
    st.subheader("Importar respostas dos distribuidores")
    result: ImportResult | None = st.session_state.get("base_result")
    if not result:
        st.info("Importe o pedido base primeiro.")
        return

    with st.form("add_quote"):
        supplier_name = st.text_input("Fornecedor", placeholder="Ex.: Fortlub")
        quote_model = st.selectbox("Modelo recebido", ["GO", "GO_ES"], format_func=lambda value: "GO ES" if value == "GO_ES" else "GO")
        quote_file = st.file_uploader("Planilha respondida", type=["xlsx"], key="quote_upload")
        submitted = st.form_submit_button("Adicionar cotação")
    if submitted:
        if not supplier_name.strip() or quote_file is None:
            st.warning("Informe o fornecedor e selecione uma planilha.")
        else:
            quote = load_supplier_quote(quote_file, supplier_name.strip(), quote_model)
            st.session_state.quotes.append(quote)
            st.session_state.consolidated = None
            st.success(f"Cotação adicionada: {supplier_name.strip()} ({len(quote.lines)} linhas lidas).")

    quotes: list[SupplierQuote] = st.session_state.get("quotes", [])
    if not quotes:
        st.info("Nenhuma resposta importada ainda.")
        return

    if st.button("Remover todas as cotações"):
        st.session_state.quotes = []
        st.session_state.consolidated = None
        st.rerun()

    for index, quote in enumerate(quotes):
        col_info, col_action = st.columns([5, 1])
        col_info.write(
            f"{quote.supplier_name} | {quote.quote_model} | "
            f"{len(quote.lines)} linhas lidas | {len(quote.issues)} pendências"
        )
        if col_action.button("Excluir", key=f"remove_quote_{index}"):
            st.session_state.quotes = [item for item_index, item in enumerate(quotes) if item_index != index]
            st.session_state.consolidated = None
            st.rerun()
    _show_issues(st, pd, [issue for quote in quotes for issue in quote.issues])


def _render_review_tab(st, pd) -> None:
    st.subheader("Conferência")
    result: ImportResult | None = st.session_state.get("base_result")
    quotes: list[SupplierQuote] = st.session_state.get("quotes", [])
    if not result:
        st.info("Importe o pedido base primeiro.")
        return
    if st.button("Consolidar preços", type="primary"):
        st.session_state.consolidated = build_consolidation(result.items, quotes, st.session_state.settings)

    consolidated: ConsolidatedOrder | None = st.session_state.get("consolidated")
    if not consolidated:
        st.info("Importe as respostas e clique em Consolidar preços.")
        return

    st.dataframe(pd.DataFrame(_consolidated_rows(consolidated)), use_container_width=True)
    _show_issues(st, pd, [issue for issue in consolidated.issues if issue.code == "PRICE_VARIATION"])
    st.text_area("Texto WhatsApp", render_whatsapp_text(consolidated), height=260)


def _render_export_tab(st) -> None:
    st.subheader("Exportar resultado")
    consolidated: ConsolidatedOrder | None = st.session_state.get("consolidated")
    if not consolidated:
        st.info("Consolide os preços primeiro.")
        return

    with tempfile.TemporaryDirectory() as tmp:
        output_path = Path(tmp) / "Pedido Distribuidor.xlsx"
        export_final_workbook(consolidated, output_path)
        data = output_path.read_bytes()

    st.download_button(
        "Baixar Pedido Distribuidor.xlsx",
        data=data,
        file_name="Pedido Distribuidor.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


def _render_receiving_tab(st, pd) -> None:
    st.subheader("Conferir recebimento por XML")
    order_file = st.file_uploader("Pedido Distribuidor.xlsx", type=["xlsx"], key="receiving_order_upload")
    xml_files = st.file_uploader(
        "XMLs das notas fiscais",
        type=["xml"],
        accept_multiple_files=True,
        key="receiving_xml_upload",
    )
    if st.button("Conferir recebimento", type="primary"):
        if order_file is None or not xml_files:
            st.warning("Envie a planilha do pedido e pelo menos um XML de nota fiscal.")
        else:
            base = load_receiving_base(order_file)
            invoices = load_nfe_xmls(xml_files)
            st.session_state.receiving_result = check_receiving(base, invoices)

    result = st.session_state.get("receiving_result")
    if not result:
        st.info("Envie a planilha exportada e os XMLs para conferir o recebimento.")
        return

    statuses = [
        "Recebido OK",
        "Parcial",
        "Pendente",
        "Sem Cotacao",
        "Divergencia de Preco",
        "Divergencia de Fornecedor",
        "Provavel Mesmo Item",
        "Item a Mais",
    ]
    counts = result.counts()
    columns = st.columns(4)
    for index, status in enumerate(statuses):
        columns[index % 4].metric(status, counts.get(status, 0))

    status_filter = st.multiselect("Status", statuses, default=statuses)
    rows = [row for row in result.rows if row.status in status_filter]
    st.dataframe(pd.DataFrame(_receiving_rows(rows)), use_container_width=True)

    with tempfile.TemporaryDirectory() as tmp:
        output_path = Path(tmp) / "Conferencia Recebimento.xlsx"
        export_receiving_workbook(result, output_path)
        data = output_path.read_bytes()

    st.download_button(
        "Baixar Conferencia Recebimento.xlsx",
        data=data,
        file_name="Conferencia Recebimento.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


def _show_issues(st, pd, issues: list[ValidationIssue]) -> None:
    if not issues:
        st.success("Nenhuma pendência encontrada.")
        return
    with st.expander(f"Pendências ({len(issues)})", expanded=True):
        st.dataframe(pd.DataFrame(_issue_rows(issues)), use_container_width=True)


def _items_rows(items) -> list[dict[str, object]]:
    return [
        {
            "Código": item.code,
            "Catálogo": item.catalog,
            "Marca": item.brand,
            "Qnt": item.quantity,
            "SubGrupo": item.subgroup,
            "Nome": item.name,
            "O": item.origin_code,
            "Origem": item.origin_label,
            "VALOR": item.last_price,
        }
        for item in items
    ]


def _consolidated_rows(consolidated: ConsolidatedOrder) -> list[dict[str, object]]:
    return [
        {
            "Código": line.item.code,
            "Catálogo": line.item.catalog,
            "Marca": line.item.brand,
            "Qnt": line.item.quantity,
            "Origem": line.item.origin_label,
            "VALOR": line.item.last_price,
            "Fornecedor": line.best_supplier,
            "Local": line.best_location,
            "Menor preço": line.best_unit_price,
            "Dif %": line.diff_percent,
            "Total": line.total_price,
            "Alertas": "; ".join(issue.message for issue in line.issues),
        }
        for line in consolidated.lines
    ]


def _issue_rows(issues: list[ValidationIssue]) -> list[dict[str, object]]:
    return [
        {
            "Severidade": issue.severity,
            "Código": issue.code,
            "Mensagem": issue.message,
            "Linha": issue.row,
            "Campo": issue.field,
            "Fornecedor": issue.supplier_name,
            "Catálogo": issue.catalog,
            "Marca": issue.brand,
        }
        for issue in issues
    ]


def _receiving_rows(rows) -> list[dict[str, object]]:
    return [
        {
            "Status": row.status,
            "Código": row.code,
            "Catálogo": row.catalog,
            "Marca": row.brand,
            "Nome": row.name,
            "Qtd Pedida": row.ordered_quantity,
            "Qtd Recebida": row.received_quantity,
            "Qtd Pendente": row.pending_quantity,
            "Fornecedor Pedido": row.expected_supplier,
            "Fornecedor NF": row.invoice_supplier,
            "Local": row.location,
            "Preço Cotado": row.quoted_price,
            "Preço NF": row.invoice_price,
            "Nota Fiscal": row.invoice_number,
            "Código XML": row.invoice_product_code,
            "Descrição XML": row.invoice_description,
            "Observação": row.note,
        }
        for row in rows
    ]
