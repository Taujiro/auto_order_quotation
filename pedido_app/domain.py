from __future__ import annotations

from dataclasses import dataclass, field


@dataclass(frozen=True)
class ValidationIssue:
    code: str
    severity: str
    message: str
    row: int | None = None
    field: str | None = None
    supplier_name: str | None = None
    catalog: str | None = None
    brand: str | None = None


@dataclass(frozen=True)
class OrderItem:
    code: str
    catalog: str
    quantity: float
    brand: str
    subgroup: str
    name: str
    origin_code: str
    origin_label: str
    last_price: float | None
    row_number: int
    stock: float | None = None

    @property
    def key(self) -> tuple[str, str]:
        return normalize_key(self.catalog), normalize_key(self.brand)


@dataclass(frozen=True)
class QuoteLine:
    catalog: str
    brand: str
    quantity: float | None
    location: str
    unit_price: float | None
    row_number: int
    supplier_name: str | None = None

    @property
    def key(self) -> tuple[str, str]:
        return normalize_key(self.catalog), normalize_key(self.brand)


@dataclass(frozen=True)
class SupplierQuote:
    supplier_name: str
    quote_model: str
    lines: list[QuoteLine]
    issues: list[ValidationIssue] = field(default_factory=list)


@dataclass(frozen=True)
class ImportResult:
    items: list[OrderItem]
    issues: list[ValidationIssue]
    source_name: str = ""
    header_row: int | None = None
    column_map: dict[str, int] = field(default_factory=dict)

    @property
    def national_count(self) -> int:
        return sum(1 for item in self.items if item.origin_label == "Nacional")

    @property
    def imported_count(self) -> int:
        return sum(1 for item in self.items if item.origin_label == "Internacional")


@dataclass(frozen=True)
class GeneratedFiles:
    go_path: str
    go_es_path: str


@dataclass(frozen=True)
class PriceOffer:
    supplier_name: str
    location: str
    unit_price: float
    quantity: float | None
    row_number: int


@dataclass(frozen=True)
class ConsolidatedLine:
    item: OrderItem
    offers: list[PriceOffer] = field(default_factory=list)
    issues: list[ValidationIssue] = field(default_factory=list)

    @property
    def best_offer(self) -> PriceOffer | None:
        if not self.offers:
            return None
        return min(self.offers, key=lambda offer: offer.unit_price)

    @property
    def best_supplier(self) -> str | None:
        return self.best_offer.supplier_name if self.best_offer else None

    @property
    def best_location(self) -> str | None:
        return self.best_offer.location if self.best_offer else None

    @property
    def best_unit_price(self) -> float | None:
        return self.best_offer.unit_price if self.best_offer else None

    @property
    def total_price(self) -> float | None:
        if self.best_unit_price is None:
            return None
        return self.best_unit_price * self.item.quantity

    @property
    def diff_percent(self) -> float | None:
        if self.best_unit_price is None or not self.item.last_price:
            return None
        return (self.best_unit_price - self.item.last_price) / self.item.last_price


@dataclass(frozen=True)
class ConsolidatedOrder:
    lines: list[ConsolidatedLine]
    issues: list[ValidationIssue]
    quotes: list[SupplierQuote] = field(default_factory=list)


def normalize_key(value: object) -> str:
    import re
    import unicodedata

    text = "" if value is None else str(value).strip().upper()
    text = "".join(
        char for char in unicodedata.normalize("NFD", text) if unicodedata.category(char) != "Mn"
    )
    return re.sub(r"\s+", " ", text)
