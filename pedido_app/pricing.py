from __future__ import annotations

from collections import Counter, defaultdict

from .config import AppSettings
from .domain import (
    ConsolidatedLine,
    ConsolidatedOrder,
    OrderItem,
    PriceOffer,
    SupplierQuote,
    ValidationIssue,
)


def build_consolidation(
    items: list[OrderItem],
    quotes: list[SupplierQuote],
    settings: AppSettings | None = None,
) -> ConsolidatedOrder:
    settings = settings or AppSettings()
    issues: list[ValidationIssue] = []
    issues.extend(issue for quote in quotes for issue in quote.issues)

    key_counts = Counter(item.key for item in items)
    duplicated_keys = {key for key, count in key_counts.items() if count > 1}
    items_by_key = {item.key: item for item in items if item.key not in duplicated_keys}
    offers_by_key: dict[tuple[str, str], list[PriceOffer]] = defaultdict(list)
    line_issues_by_key: dict[tuple[str, str], list[ValidationIssue]] = defaultdict(list)

    for item in items:
        if item.key in duplicated_keys:
            issue = ValidationIssue(
                "DUPLICATE_ITEM_KEY",
                "error",
                f"Consolidação bloqueada para chave duplicada: {item.catalog} / {item.brand}.",
                row=item.row_number,
                catalog=item.catalog,
                brand=item.brand,
            )
            issues.append(issue)
            line_issues_by_key[item.key].append(issue)

    for quote in quotes:
        for line in quote.lines:
            supplier_name = line.supplier_name or quote.supplier_name
            if line.key not in items_by_key:
                if line.unit_price is not None:
                    issues.append(
                        ValidationIssue(
                            "QUOTE_NOT_IN_ORDER",
                            "warning",
                            f"Cotação de {supplier_name} não encontrada no pedido.",
                            row=line.row_number,
                            supplier_name=supplier_name,
                            catalog=line.catalog,
                            brand=line.brand,
                        )
                    )
                continue

            item = items_by_key[line.key]
            if line.unit_price is None:
                issue = ValidationIssue(
                    "EMPTY_PRICE",
                    "info",
                    f"{supplier_name} sem preço para {line.catalog} / {line.brand}.",
                    row=line.row_number,
                    supplier_name=supplier_name,
                    catalog=line.catalog,
                    brand=line.brand,
                )
                issues.append(issue)
                line_issues_by_key[item.key].append(issue)
                continue
            if line.unit_price <= 0:
                issue = ValidationIssue(
                    "INVALID_PRICE",
                    "warning",
                    f"{supplier_name} informou preço zero ou negativo.",
                    row=line.row_number,
                    supplier_name=supplier_name,
                    catalog=line.catalog,
                    brand=line.brand,
                )
                issues.append(issue)
                line_issues_by_key[item.key].append(issue)
                continue

            if line.quantity is not None and line.quantity != item.quantity:
                issue = ValidationIssue(
                    "QUANTITY_MISMATCH",
                    "warning",
                    f"Quantidade cotada ({line.quantity:g}) diferente do pedido ({item.quantity:g}).",
                    row=line.row_number,
                    supplier_name=supplier_name,
                    catalog=line.catalog,
                    brand=line.brand,
                )
                issues.append(issue)
                line_issues_by_key[item.key].append(issue)

            if item.last_price and item.last_price > 0:
                diff_percent = (line.unit_price - item.last_price) / item.last_price
                if abs(diff_percent) > settings.price_variation_limit:
                    issue = ValidationIssue(
                        "PRICE_VARIATION",
                        "warning",
                        f"Preço de {supplier_name} varia {diff_percent:.1%} contra o último preço.",
                        row=line.row_number,
                        supplier_name=supplier_name,
                        catalog=line.catalog,
                        brand=line.brand,
                    )
                    issues.append(issue)
                    line_issues_by_key[item.key].append(issue)

            offers_by_key[item.key].append(
                PriceOffer(
                    supplier_name=supplier_name,
                    location=line.location,
                    unit_price=line.unit_price,
                    quantity=line.quantity,
                    row_number=line.row_number,
                )
            )

    consolidated_lines: list[ConsolidatedLine] = []
    for item in items:
        line_issues = list(line_issues_by_key[item.key])
        if not offers_by_key.get(item.key):
            issue = ValidationIssue(
                "NO_VALID_QUOTE",
                "info",
                "Item sem cotação válida.",
                row=item.row_number,
                catalog=item.catalog,
                brand=item.brand,
            )
            issues.append(issue)
            line_issues.append(issue)
        consolidated_lines.append(
            ConsolidatedLine(
                item=item,
                offers=sorted(offers_by_key.get(item.key, []), key=lambda offer: offer.unit_price),
                issues=line_issues,
            )
        )

    return ConsolidatedOrder(consolidated_lines, issues, quotes)
