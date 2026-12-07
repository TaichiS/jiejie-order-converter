"""Apply the 2026-12-03 ERP workbook's pairings to output cells only."""
from functools import lru_cache
import json
from pathlib import Path

_MAPPING_PATH = Path(__file__).resolve().parents[1] / "data" / "erp_export_skus.json"


@lru_cache(maxsize=1)
def _mapping() -> dict[str, str]:
    return json.loads(_MAPPING_PATH.read_text(encoding="utf-8"))


def export_sku(sku, name=""):
    if not isinstance(sku, str):
        return sku
    code = sku.strip()
    name = str(name or "")
    # The corrected workbook distinguishes coffee and drink cards.
    # Do not assign a gift card to a known, conflicting historical name.
    if code == "E52990004" and any(word in name for word in ("飲料", "青茶")):
        return sku
    if code == "E52810039" and any(word in name.lower() for word in ("水杯", "bbox", "咖啡", "美式")):
        return sku
        return sku
    # These updated master products say pork; the legacy catalog says beef.
    if code in {"D50800008", "D51000004"} and "牛" in name:
        return sku
    return _mapping().get(code, sku)


def export_row(row, index: int) -> list:
    output = list(row)
    output[index] = export_sku(output[index], output[index + 1])
    return output


@lru_cache(maxsize=1)
def _legacy_codes() -> dict[str, tuple[str, ...]]:
    grouped: dict[str, list[str]] = {}
    for old, new in _mapping().items():
        grouped.setdefault(new, []).append(old)
    return {new: tuple(codes) for new, codes in grouped.items()}


def legacy_codes(new_sku: str) -> tuple[str, ...]:
    return _legacy_codes().get(new_sku, ())


@lru_cache(maxsize=1)
def _warehouses() -> dict[str, str]:
    path = _MAPPING_PATH.with_name("erp_warehouses.json")
    return json.loads(path.read_text(encoding="utf-8"))


def export_warehouse(exported_sku: str) -> int | None:
    """Use the ERP warehouse for the actual exported SKU; never guess."""
    warehouse = _warehouses().get(exported_sku)
    return int(warehouse) if warehouse is not None else None


def freight_sku(*, is_family: bool) -> str:
    # FamilyMart freight has no old-code cell in the workbook. The
    # converter already knows this is a generated FamilyMart freight row.
    return "Z000002" if is_family else export_sku("F59900001")
