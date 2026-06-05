from __future__ import annotations

from dataclasses import dataclass, field


NATIONAL_ORIGINS = {"0", "5"}
IMPORTED_ORIGINS = {"1", "2", "3", "8"}
KNOWN_ORIGINS = NATIONAL_ORIGINS | IMPORTED_ORIGINS
DEFAULT_PRICE_VARIATION_LIMIT = 0.50


COLUMN_ALIASES: dict[str, set[str]] = {
    "code": {"codigo", "cod", "código", "cod produto", "codigo produto"},
    "stock": {"saldo atual", "saldo", "estoque"},
    "catalog": {"catalogo", "catálogo", "cat", "referencia", "referência"},
    "quantity": {"qnt", "qtd", "qtde", "quant", "quantidade"},
    "brand": {"marca", "fabricante"},
    "subgroup": {"subgrupo", "sub grupo", "grupo"},
    "name": {"nome", "descricao", "descrição", "produto", "item"},
    "origin": {"o", "origem", "ori n", "origem n"},
    "last_price": {"valor", "ultimo preco", "último preço", "preco", "preço", "valor unit"},
    "price_go": {"preco go", "preço go", "go", "valor go"},
    "price_es": {"preco es", "preço es", "es", "valor es"},
}


BASE_REQUIRED_FIELDS = ("code", "catalog", "quantity", "brand", "origin", "last_price")
QUOTE_REQUIRED_FIELDS = ("catalog", "brand", "quantity")


DEFAULT_SUPPLIERS = [
    "Fortlub",
    "Peças Brasil",
    "Embrepar",
    "Vespor",
    "Comdip",
    "Kaizen",
    "Eletropar",
    "Disape",
    "DPK",
    "Cobra",
    "Sama",
]


@dataclass(frozen=True)
class AppSettings:
    price_variation_limit: float = DEFAULT_PRICE_VARIATION_LIMIT
    suppliers: list[str] = field(default_factory=lambda: list(DEFAULT_SUPPLIERS))
