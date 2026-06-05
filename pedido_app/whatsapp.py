from __future__ import annotations

from collections import defaultdict

from .domain import ConsolidatedLine, ConsolidatedOrder, normalize_key


def render_whatsapp_messages_by_distributor(consolidated: ConsolidatedOrder) -> list[tuple[str, str, str]]:
    grouped: dict[tuple[str, str], list[ConsolidatedLine]] = defaultdict(list)
    for line in consolidated.lines:
        if line.best_offer:
            grouped[(line.best_offer.supplier_name, line.best_offer.location)].append(line)

    messages: list[tuple[str, str, str]] = []
    for (supplier, location), lines in sorted(grouped.items()):
        blocks = [f"{supplier} - {location}"]
        for line in sorted(lines, key=lambda item: (normalize_key(item.item.brand), normalize_key(item.item.catalog))):
            unit_price = _format_currency(line.best_unit_price or 0)
            total_price = _format_currency(line.total_price or 0)
            blocks.append(
                f"{line.item.catalog} | {line.item.brand} | Qtd {_format_quantity(line.item.quantity)} | "
                f"{unit_price} | Total {total_price}"
            )
        messages.append((supplier, location, "\n".join(blocks).strip()))
    return messages


def render_whatsapp_text(consolidated: ConsolidatedOrder) -> str:
    messages = render_whatsapp_messages_by_distributor(consolidated)
    if not messages:
        return "Nenhum item com cota\u00e7\u00e3o v\u00e1lida para enviar."
    return "\n\n".join(message for _, _, message in messages)


def _format_currency(value: float) -> str:
    text = f"R$ {value:,.2f}"
    return text.replace(",", "X").replace(".", ",").replace("X", ".")


def _format_quantity(value: float) -> str:
    if float(value).is_integer():
        return str(int(value))
    return f"{value:g}".replace(".", ",")
