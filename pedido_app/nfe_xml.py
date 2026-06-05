from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import BinaryIO
from xml.etree import ElementTree


XmlInput = str | bytes | Path | BinaryIO


@dataclass(frozen=True)
class NFeItem:
    product_code: str
    description: str
    quantity: float
    unit_price: float
    total_price: float


@dataclass(frozen=True)
class NFeInvoice:
    number: str
    supplier_name: str
    items: list[NFeItem]


def load_nfe_xmls(files: list[XmlInput]) -> list[NFeInvoice]:
    return [load_nfe_xml(file) for file in files]


def load_nfe_xml(file: XmlInput) -> NFeInvoice:
    root = ElementTree.fromstring(_read_xml(file))
    ns = {"nfe": "http://www.portalfiscal.inf.br/nfe"}
    number = _find_text(root, ".//nfe:ide/nfe:nNF", ns)
    supplier_name = _find_text(root, ".//nfe:emit/nfe:xNome", ns)
    items: list[NFeItem] = []
    for det in root.findall(".//nfe:det", ns):
        items.append(
            NFeItem(
                product_code=_find_text(det, ".//nfe:prod/nfe:cProd", ns),
                description=_find_text(det, ".//nfe:prod/nfe:xProd", ns),
                quantity=_to_float(_find_text(det, ".//nfe:prod/nfe:qCom", ns)),
                unit_price=_to_float(_find_text(det, ".//nfe:prod/nfe:vUnCom", ns)),
                total_price=_to_float(_find_text(det, ".//nfe:prod/nfe:vProd", ns)),
            )
        )
    return NFeInvoice(number=number, supplier_name=supplier_name, items=items)


def _read_xml(file: XmlInput) -> bytes:
    if isinstance(file, bytes):
        return file
    if isinstance(file, str):
        path = Path(file)
        if path.exists():
            return path.read_bytes()
        return file.encode("utf-8")
    if isinstance(file, Path):
        return file.read_bytes()
    if hasattr(file, "seek"):
        file.seek(0)
    return file.read()


def _find_text(root, path: str, ns: dict[str, str]) -> str:
    element = root.find(path, ns)
    if element is None or element.text is None:
        return ""
    return element.text.strip()


def _to_float(value: str) -> float:
    if not value:
        return 0
    return float(value.replace(",", "."))
